VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "EventControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｲﾍﾞﾝﾄ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：EventControl.cls
' ﾌｧｲﾙの説明：DATAID-CEID-RPTID-VIDﾘﾝｸを利用してｲﾍﾞﾝﾄ報告を発生させる機能を提供するﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/03/09 By T.Tometsuka. 設計
'                       Rev 00      2009/03/24 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/04/01 By T.Tometsuka. 各部修正
'                       Rev 02      2009/04/28 By T.Tometsuka. ﾓｰﾄﾞ移行時のS6F11/12ｼｰｹﾝｽ修正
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
' ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private FmclsListDATAID         As New DataidFolder     ' DATAIDのﾌｫﾙﾀﾞ
Private FmclsListCEID           As New CeidFolder       ' CEIDのﾌｫﾙﾀﾞ
Private FmclsListRPTID          As New RptidFolder      ' RPTIDのﾌｫﾙﾀﾞ
Private FmclsListVID            As New VidFolder        ' VIDのﾌｫﾙﾀﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' ﾃﾞｰﾀﾌｧｲﾙの名称
Private Const MDEF_DATAID_FILE  As String = SYS_MAIN_DIR & SYS_SUB_DIR & SYS_LIST3_DIR & SYS_LIST3_DIR_SUB_SEMI & "DataidDefine.ldd"
Private Const MDEF_CEID_FILE    As String = SYS_MAIN_DIR & SYS_SUB_DIR & SYS_LIST3_DIR & SYS_LIST3_DIR_SUB_SEMI & "CeidDefine.ldd"
Private Const MDEF_RPTID_FILE   As String = SYS_MAIN_DIR & SYS_SUB_DIR & SYS_LIST3_DIR & SYS_LIST3_DIR_SUB_SEMI & "RptidDefine.ldd"
Private Const MDEF_VID_FILE     As String = SYS_MAIN_DIR & SYS_SUB_DIR & SYS_LIST3_DIR & SYS_LIST3_DIR_SUB_SEMI & "VidDefine.ldf"

' ｼｰｹﾝｽの定義名
Private Const MDEF_SEQNAME_EventReportSend      As String = "EventReportSend"       ' ｲﾍﾞﾝﾄ報告(s6f5/6、s6f11/12)のｼｰｹﾝｽ
Private Const MDEF_SEQNAME_EventReportDefine    As String = "EventReportDefine"     ' ｲﾍﾞﾝﾄﾚﾎﾟｰﾄ定義ｼｰｹﾝｽ
Private Const MDEF_SEQNAME_EventReportLink      As String = "EventReportLink"       ' ｲﾍﾞﾝﾄﾚﾎﾟｰﾄﾘﾝｸ定義ｼｰｹﾝｽ
Private Const MDEF_SEQNAME_EventReportEnable    As String = "EventReportEnable"     ' ｲﾍﾞﾝﾄﾚﾎﾟｰﾄﾘﾝｸ設定ｼｰｹﾝｽ
Private Const MDEF_SEQNAME_EventReportRequest   As String = "EventReportRequest"    ' ｲﾍﾞﾝﾄﾚﾎﾟｰﾄ報告要求ｼｰｹﾝｽ
Private Const MDEF_SEQNAME_HostMultiBlock       As String = "HostMultiBlock"        ' HOST主導のs2f39/40(ﾏﾙﾁﾌﾞﾛｯｸ通知)ｼｰｹﾝｽ
Private Const MDEF_SEQNAME_IndividualReportRequest   As String = "IndividualReportRequest"  ' 個別要求ﾚﾎﾟｰﾄ定義ｼｰｹﾝｽ
' Ins. 2015/10/01 by T.Yamashita ===> ' 20210514 allen add
Private Const MDEF_SEQNAME_DataVarListRequest   As String = "DataVarListRequest"    ' 装置ﾃﾞｰﾀ変数ﾘｽﾄ報告ｼｰｹﾝｽ
Private Const MDEF_SEQNAME_CollectionEventListRequest   As String = "CollectionEventListRequest"    ' 装置ﾃﾞｰﾀ変数ﾘｽﾄ報告ｼｰｹﾝｽ
' <===
' ｽﾄﾗｸﾁｬ用のｱｲﾃﾑ名定義
Private Const MDEF_VARNAME_CeidCount    As String = "CeidCount"     '  CEID数 変数名
Private Const MDEF_VARNAME_RptidCount   As String = "RptidCount"    '  ﾚﾎﾟｰﾄID数 変数名
Private Const MDEF_DLISTNAME_RptidCount As String = "RptidCount"    '  RPTID数 ﾀﾞｲﾅﾐｯｸﾘｽﾄ名
Private Const MDEF_DLISTNAME_VidCount   As String = "VidCount"      '  VID数 ﾀﾞｲﾅﾐｯｸﾘｽﾄ名
Private Const MDEF_ITEMNAME_DATAID      As String = "DATAID"        '  ｲﾍﾞﾝﾄﾃﾞｰﾀID
Private Const MDEF_ITEMNAME_CEID        As String = "CEID"          '  ｺﾚｸｼｮﾝｲﾍﾞﾝﾄID
Private Const MDEF_ITEMNAME_CEED        As String = "CEED"          '  収集ｲﾍﾞﾝﾄ有/無効
Private Const MDEF_ITEMNAME_RPTID       As String = "RPTID"         '  ﾚﾎﾟｰﾄID
Private Const MDEF_ITEMNAME_VID         As String = "VID"           '  VID
' Ins. 2015/10/01 by T.Yamashita ===> ' 2021054 allen add
Private Const MDEF_ITEMNAME_VIDNAME     As String = "VIDNAME"       '  VIDNAME
Private Const MDEF_ITEMNAME_UNITS       As String = "UNITS"         '  UNITS
Private Const MDEF_ITEMNAME_CEIDNAME    As String = "CENAME"        '  CEIDNAME
' <===


Private Const MDEF_ITEMNAME_DATALENGTH  As String = "DATALENGTH"    '  ﾃﾞｰﾀ長
Private Const MDEF_ITEMNAME_DRACK       As String = "DRACK"         '  s2f34のDRACK

Private Const MDEF_ITEMNAME_LRACK       As String = "LRACK"         '  s2f36のLRACK

Private Const MDEF_ITEMNAME_ERACK       As String = "ERACK"         '  s2f38のERACK
Private Const MDEF_ITEMNAME_GRANT       As String = "GRANT"         '  s2f40のGRANT
Private Const MDEF_ITEMNAME_GRANT6      As String = "GRANT6"        '  s6f6のGRANT6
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
Private mtypSessionConfig       As T_SEMI_SessionConfigType         ' ｾｯｼｮﾝ設定ﾃﾞｰﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CreateEventReport
' 機  能：新たなｲﾍﾞﾝﾄを追加する
' 引  数：E_EventCtrlDATAID : DATAID列挙値
'         StringListClass   : 付帯ﾊﾟﾗﾒｰﾀﾘｽﾄ (省略可能)
' 戻り値：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  0以下:異常  1～:生成されたｼｰｹﾝｽのﾊﾝﾄﾞﾙ (複数同時生成の場合、先頭のもの)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CreateEventReport(ByVal enmDataid As E_EventCtrlDATAID, _
                                  Optional ByRef pArgList As StringListClass = Nothing) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim strLog  As String
    
    
    lngRet = -1
    lngAns = -1
    
    If g_clsSemiControl.SessionCtrl.Status_LineMode = 0 Then
        Call zsubLogEvt("EventControl.CreateEventReport: sequence generation in OFF-LINE state omitted [DATAID:" & Format(CLng(enmDataid), "00") & "]")
        lngRet = 0
        GoTo ExitFunc
    End If
        
    strLog = "DATAID:" & Format(CLng(enmDataid), "000")
    lngAns = zfunCreateDataIdSeq(enmDataid, pArgList)
    
    ' 生成結果ﾛｸﾞ
    If 0 <= lngAns Then
        strLog = "EventControl.CreateEventReport:" & strLog & "generation sequence handle <" & Trim(CStr(lngAns)) & ">"
        Call zsubLogEvt(strLog)
        Call g_clsSemiControl.ChargeEvent(lngAns)
    Else
        strLog = "EventControl.CreateEventReport:" & strLog & "reason for sequence generation failure Reason:" & Trim(CStr(lngAns))
        Call zsubLogEvt(strLog, True)
    End If
    
    lngRet = lngAns
    
ExitFunc:
    CreateEventReport = lngRet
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
    
    ' ｾｯｼｮﾝの起動状態を確認
    If (g_clsSemiControl Is Nothing) Then
        lngRet = -2     ' ｾｯｼｮﾝ未起動
        GoTo ExitFunc
    End If
    If (g_clsSemiControl.SessionCtrl Is Nothing) Then
        lngRet = -3     ' ｾｯｼｮﾝ未起動
        GoTo ExitFunc
    End If
    
    ' ｾｯｼｮﾝ設定ﾃﾞｰﾀを取得
    Call SEMILIB_ConfigMemGet(mtypSessionConfig)
    
    ' DATAID-CEID-RPTID-VIDﾘﾝｸの初期化
    lngAns = zfunDataidLinkInit
    If lngAns <> 0 Then
        lngRet = -4
        GoTo ExitFunc
    End If
    
    lngRet = 0
        
ExitFunc:
    ExecInitialize = lngRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListCEID
' 出   力：CEIDﾘｽﾄへの参照
' ===========================================================================
Public Property Get ListCEID() As CeidFolder

    Set ListCEID = FmclsListCEID
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListDATAID
' 出   力：DATAIDﾘｽﾄへの参照
' ===========================================================================
Public Property Get ListDATAID() As DataidFolder

    Set ListDATAID = FmclsListDATAID
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListRPTID
' 出   力：RPTIDﾘｽﾄへの参照
' ===========================================================================
Public Property Get ListRPTID() As RptidFolder

    Set ListRPTID = FmclsListRPTID
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListVID
' 出   力：VIDﾘｽﾄへの参照
' ===========================================================================
Public Property Get ListVID() As VidFolder

    Set ListVID = FmclsListVID
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ProcessEvent
' 機  能：ｲﾍﾞﾝﾄの推移を受け取る
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  (処理した場合は0として返す)
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ProcessEvent(ByRef lngSeqHandle As Long)

    Dim strName As String


    If (g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle) Is Nothing) Then
        Call zsubLogEvt("EventControl.ProcessEvent: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    strName = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle).Name
    strName = Left(strName, InStrRev(strName, "_", , vbTextCompare) - 1)
    
    
    ' 本ﾓｼﾞｭｰﾙの対応ｼｰｹﾝｽごとに振り分け (とは言え、このﾓｼﾞｭｰﾙではｲﾍﾞﾝﾄﾚﾎﾟｰﾄしか対応してない)
    Select Case strName
    
        Case UCase(MDEF_SEQNAME_EventReportSend)
            Call zsubSeqEventReport(lngSeqHandle)
        
        Case UCase(MDEF_SEQNAME_EventReportDefine)
            Call zsubSeqEventReportDefine(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_EventReportLink)
            Call zsubSeqEventReportLink(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_EventReportEnable)
            Call zsubSeqEventReportEnable(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_EventReportRequest)
            Call zsubSeqEventReportRequest(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_IndividualReportRequest)
            Call zsubSeqIndividualReportRequest(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_HostMultiBlock)
            Call zsubSeqHostMultiBlock(lngSeqHandle)
' Ins.2015/10/01 by T.Yamashita ===> ' 20210514 allen add
        Case UCase(MDEF_SEQNAME_DataVarListRequest)
            Call zsubSeqDataVarListRequest(lngSeqHandle)
        
        Case UCase(MDEF_SEQNAME_CollectionEventListRequest)
            Call zsubSeqCollectionEventListRequest(lngSeqHandle)
        ' <===
        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zfunCreateDataIdSeq
' 機  能：DATAID指定でｼｰｹﾝｽを生成する
' 引  数：E_EventCtrlDATAID : DATAID列挙値
'         StringListClass   : 引数ﾘｽﾄ (各ｼｰｹﾝｽで必要・不要・個数は異なる)
' 戻り値：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ値
' ---------------------------------------------------------------------------
Private Function zfunCreateDataIdSeq(ByVal enmDataid As E_EventCtrlDATAID, _
                                     Optional ByRef pArgList As StringListClass = Nothing) As Long

    Dim lngRet      As Long
    Dim lngLp       As Long
    Dim lngCt       As Long
    Dim lngIdx      As Long
    Dim lngAns      As Long
    Dim lngRCT      As Long
    Dim lngVCT      As Long
    Dim lngVar      As Long
    Dim lngVar1     As Long
    Dim lngVar2     As Long
    Dim lngList1    As Long
    Dim lngList2    As Long
    Dim lngByte     As Long
    Dim lngHndlSeq  As Long
    Dim lngByteSize As Long
    Dim lngSeqStep  As Long
    Dim strVName    As String
    Dim strVData    As String
    Dim strItem     As String
    Dim pRPTID      As RptidUnit
    Dim pCEID       As CeidUnit
    Dim pDATAID     As DataidUnit
    Dim pVID        As VidUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pOpal       As New OpalClass
    Dim pLine       As New StringListClass
    Dim pList       As New StringListClass
    Dim pStruct     As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    
    ' DATAIDからDATAIDﾕﾆｯﾄを参照
    Set pDATAID = Me.ListDATAID.UnitByDataid(enmDataid)
    If (pDATAID Is Nothing) Then
        Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: unknown DATAID [DATAID: " & Format(CLng(enmDataid), "000") & "]", True)
        lngRet = -2 ' 未知のDATAID (ここに来るまでにｾｯﾄされているので通常起きません)
        GoTo ExitFunc
    End If
    
    ' DATAIDの有効性ﾁｪｯｸ
    If pDATAID.CeidCount < 1 Then
        ' 報告すべきCEIDﾘﾝｸなし (完了)
        Call zsubLogEvt("Omit sequence generation by DATAID without CEID link [DATAID: " & Format(CLng(enmDataid), "000") & "]")
        lngRet = 0
        GoTo ExitFunc
    End If
    
    ' DATAIDﾕﾆｯﾄからCEIDﾕﾆｯﾄを参照
    Set pCEID = Me.ListCEID.UnitByCeid(pDATAID.CeidName(0))
    If (pCEID Is Nothing) Then
        Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: unknown CEID [CEID: " & pDATAID.CeidName(0) & "]", True)
        lngRet = -3 ' 未知のCEID (存在するCEIDが参照できない矛盾したｴﾗｰ、通常起きません)
        GoTo ExitFunc
    End If
    

    ' CEIDの有効性検証
    If Not pCEID.blnEnable Then
        ' 現在無効化されている
        Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: rejection setting omit sequence generation by CEID [CEID: " & pCEID.strCEID & "]")
                
        lngRet = 0
        GoTo ExitFunc
    End If
    
    If pCEID.RptidCount < 1 Then
        ' 現在L0化されている
        Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: generate L0 sequence with CEID with no RPTID link [CEID: " & pCEID.strCEID & "]")
    End If
    
    ' VIDﾘﾝｸ検証
    If 0 < pCEID.RptidCount Then
        lngCt = 0
        lngLp = 0
        Do While (lngLp < pCEID.RptidCount)
            Set pRPTID = Me.ListRPTID.UnitByRptid(pCEID.RptidName(lngLp))
            If (pRPTID Is Nothing) Then
                Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: unknown RPTID [RPTID: " & pCEID.RptidName(lngLp) & "]", True)
                lngRet = -4 ' 未知のRPTID (存在するRPTIDが参照できない矛盾したｴﾗｰ、通常起きません)
                GoTo ExitFunc
            End If
            lngCt = lngCt + pRPTID.VidCount
            Set pRPTID = Nothing
            lngLp = lngLp + 1
        Loop
        If lngCt < 1 Then
            ' 現在無効化されている
            Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: omit sequence generation by CEID with RPTID without VID link [CEID:" & pCEID.strCEID & "]")
            lngRet = 0
            GoTo ExitFunc
        End If
    End If
        
    ' ｼｰｹﾝｽを生成
    lngHndlSeq = g_clsSemiControl.SessionCtrl.ExecSequenceCreate(MDEF_SEQNAME_EventReportSend)
    If lngHndlSeq <= 0 Then
        Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: sequence generation error [SEQ:" & MDEF_SEQNAME_EventReportSend & "result: " & Trim(CStr(lngHndlSeq)) & "]", True)
        lngRet = -10
        GoTo ExitFunc
    End If
    
    ' ｼｰｹﾝｽにｱﾀｯﾁ
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngHndlSeq)
    If pSEQ Is Nothing Then
        Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: sequence unavailable [SEQ: " & MDEF_SEQNAME_EventReportSend & "]", True)
        lngRet = -11
        GoTo ExitFunc
    End If
    
    ' ｼｰｹﾝｽのS6F11ｽﾃｯﾌﾟの有効性検証 (0:S6F5 1:S6F6 2:S6F11 3:S6F12 ･･･というｼｰｹﾝｽがﾌｧｲﾙ定義されている事を前提としている)
    If (pSEQ.StepByIndex(2) Is Nothing) Then
        Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: sequence step reference not possible [SEQ:" & MDEF_SEQNAME_EventReportSend & " STEP:2]", True)
        lngRet = -12
        GoTo ExitFunc
    End If
    
    ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
    Set pSFD = pSEQ.StepByIndex(2).prSFUnit     ' ←は As New ﾒﾝﾊﾞなので必ず参照できる
    
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの内蔵ﾃﾞｰﾀの初期化
    Call pSFD.Clear
    
    
    ' 動的ｽﾄﾗｸﾁｬの生成とｱｲﾃﾑﾃﾞｰﾀの代入
    lngByteSize = 0
    With pStruct
    
        Call .Clear
        
        ' L.3
        Call .Add("L.3 {")
          lngByteSize = lngByteSize + 2
        
          ' 1,<DATAID>
          Call .Add("  1,<" & MDEF_ITEMNAME_DATAID & ">")
            lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_DATAID, 0, pOpal.CLngDef(enmDataid), lngByte)
            If lngAns <> 0 Then
                Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_DATAID & "result: " & Trim(CStr(lngAns)) & "]", True)
                lngRet = -13
                GoTo ExitFunc
            End If
            lngByteSize = lngByteSize + 2 + lngByte
        
          ' 2,<CEID>
          Call .Add("  2,<" & MDEF_ITEMNAME_CEID & ">")
            lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_CEID, 0, pOpal.CLngDef(pCEID.strCEID), lngByte)
            If lngAns <> 0 Then
                Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_CEID & "result: " & Trim(CStr(lngAns)) & "]", True)
                lngRet = -13
                GoTo ExitFunc
            End If
            lngByteSize = lngByteSize + 2 + lngByte
        
          ' 3,L.RPTID数
          Call .Add("  3,L." & Trim(CStr(pCEID.RptidCount)) & " {")
            lngByteSize = lngByteSize + 2
        
            If pCEID.RptidCount > 1 Then
                Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_RPTID).Resize(pCEID.RptidCount)
            End If
        
            lngRCT = 0
            Do While (lngRCT < pCEID.RptidCount)
        
                ' RPTIDｲﾝﾃﾞｯｸｽ,L.2
                Call .Add("      " & Trim(CStr(lngRCT + 1)) & ",L.2 {")
                  lngByteSize = lngByteSize + 2
            
                  Set pRPTID = Me.ListRPTID.UnitByRptid(pCEID.RptidName(lngRCT))
            
                  ' 1,<RPTID[RPTIDｲﾝﾃﾞｯｸｽ]>
                  Call .Add("          1,<" & MDEF_ITEMNAME_RPTID & "[" & Trim(CStr(lngRCT)) & "]>")
                    lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_RPTID, lngRCT, pOpal.CLngDef(pRPTID.strRptid), lngByte)
                    If lngAns <> 0 Then
                        Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_RPTID & " result: " & Trim(CStr(lngAns)) & "]", True)
                        lngRet = -13
                        GoTo ExitFunc
                    End If
                    lngByteSize = lngByteSize + 2 + lngByte
            
                  ' 2,L.VID数
                  Call .Add("          2,L." & Trim(CStr(pRPTID.VidCount)) & " {")
                    lngByteSize = lngByteSize + 2
                    
                    lngVCT = 0
                    Do While (lngVCT < pRPTID.VidCount)
            
                        Set pVID = Me.ListVID.UnitByVID(pRPTID.VidName(lngVCT))
                
                        strItem = zfunVidTypeToStr(pVID.Unit.ItemMode)
                        If strItem = "" Then
                            ' 未知のｱｲﾃﾑﾀｲﾌﾟ
                            lngRet = -6
                            GoTo ExitFunc
                        End If
                
                        If pVID.Unit.IsString Then
                            ' ｱｲﾃﾑ長を示す文字をFix
                            strItem = Replace(strItem, "*", Trim(CStr(pVID.Unit.length)), , , vbTextCompare)
                        End If
                        
                        ' ｱｲﾃﾑ配列数をFix
                        lngAns = zfunSetSFItemArray(pSFD, strItem, pVID.Unit.Count, lngIdx)
                        If lngAns <> 0 Then
                            Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: SFD item array number set abnormality [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                            lngRet = -13
                            GoTo ExitFunc
                        End If
                    
                        If 0 < pVID.lngList Then
                        
                            If pVID.Unit.LengthZero Then
                                ' VIDｲﾝﾃﾞｯｸｽ,L.ITEM配列数
                                Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L.0 {")
                                Call .Add("   }")
                            
                            Else
                                ' Listの2階層目がある場合
                                If pVID.lngList > 1 Then
                                
                                    lngList2 = pVID.lngList
                                    lngList1 = pVID.Unit.Count \ lngList2
                                     
                                    ' VIDｲﾝﾃﾞｯｸｽ,L.ITEM配列数
                                    Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L." & Trim(CStr(lngList1)) & " {")
                                    lngByteSize = lngByteSize + 2
                                    
                                    lngVar& = 0
                                    lngVar1& = 0
                                    Do While (lngVar1 < lngList1)
                                        ' VIDｲﾝﾃﾞｯｸｽ,L.ITEM配列数
                                        Call .Add("              " & Trim(CStr(lngVar1& + 1)) & ",L." & Trim(CStr(lngList2)) & " {")
                                        lngByteSize = lngByteSize + 2
                                        
                                        lngVar2& = 0
                                        Do While (lngVar2 < lngList2)
                                            ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                            Call .Add("                 " & Trim(CStr(lngVar2 + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx + lngVar - 1&)) & "]>")
                                            lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx + lngVar - 1&, pVID.Unit.Value(lngVar))
                                            If lngAns <> 0 Then
                                                Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                                lngRet = -13
                                                GoTo ExitFunc
                                            End If
    
                                            lngByteSize = lngByteSize + 2 + lngByte
                                            lngVar2& = lngVar2& + 1
                                            lngVar = lngVar + 1
                                        Loop
                                        Call .Add("                  }")
                                        lngVar1& = lngVar1& + 1
                                    Loop
                                    Call .Add("                }")
                            
                            
                                ' Listが1階層のみの場合
                                Else
      
                                    ' VIDｲﾝﾃﾞｯｸｽ,L.ITEM配列数
                                    Call .Add("              " & Trim(CStr(lngVCT + 1)) & ",L." & Trim(CStr(pVID.Unit.Count)) & " {")
                                    lngByteSize = lngByteSize + 2
                                      
                                    lngVar = 0
                                    Do While (lngVar < pVID.Unit.Count)
                                          
                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                        Call .Add("                  " & Trim(CStr(lngVar + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx + lngVar - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx + lngVar - 1&, pVID.Unit.Value(lngVar), lngByte)
                                        If lngAns <> 0 Then
                                            Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngRet = -13
                                            GoTo ExitFunc
                                        End If
                                        lngByteSize = lngByteSize + 2 + lngByte
                                        lngVar = lngVar + 1
                                    Loop
                                    Call .Add("                }")
                        
                                End If
                            End If
                        Else
                        
                            ' VIDｲﾝﾃﾞｯｸｽ,<ITEM[0固定]>
                            Call .Add("              " & Trim(CStr(lngVCT + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                            lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, pVID.Unit.Value, lngByte)
                            If lngAns <> 0 Then
                                Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: SFD item set error [SFD: " & pSFD.NameSF & " ITEM: " & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                lngRet = -13
                                GoTo ExitFunc
                            End If
                            lngByteSize = lngByteSize + 2 + lngByte
                            
                        End If
                
                        Set pVID = Nothing
                        lngVCT = lngVCT + 1
                    
                    Loop
                    Call .Add("            }")
                    
                  Call .Add("        }")
            
                  Set pRPTID = Nothing
                  lngRCT = lngRCT + 1
            Loop
            
            Call .Add("    }")
          Call .Add("}")
    
    End With
            
            
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝへｽﾄﾗｸﾁｬの登録
    lngAns = pSFD.ExecDynamicStruct(pStruct)
    If lngAns <> 0 Then
        Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: SFD dynamic structure definition abnormality [SFD: " & pSFD.NameSF & "result: " & Trim(CStr(lngAns)) & "]", True)
        lngRet = -14
        GoTo ExitFunc
    End If
    
    
    ' ﾒﾃﾞｲｱﾀｲﾌﾟ別の処理
    If Not mtypSessionConfig.blnType Then
        ' SECSの場合のみ
        
        ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのｻｲｽﾞﾁｪｯｸ
        If 244 < lngByteSize Then
        
            ' ﾏﾙﾁﾌﾞﾛｯｸはS6F5(ｽﾃｯﾌﾟ0)から開始
            lngSeqStep = 0
            
            ' S6F5参照
            If (pSEQ.StepByIndex(0) Is Nothing) Then
                Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: sequence step reference not possible [SEQ:" & MDEF_SEQNAME_EventReportSend & " STEP:0]", True)
                lngRet = -12
                GoTo ExitFunc
            End If
            
            ' <DATAID>ｾｯﾄ
            lngAns = zfunSetSFItemSingle(pSEQ.StepByIndex(0).prSFUnit, MDEF_ITEMNAME_DATAID, 0, pOpal.CLngDef(enmDataid))
            If lngAns <> 0 Then
                Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_DATAID & "result: " & Trim(CStr(lngAns)) & "]", True)
                lngRet = -13
                GoTo ExitFunc
            End If
            
            ' <DATALENGTH>ｾｯﾄ
            lngAns = zfunSetSFItemSingle(pSEQ.StepByIndex(0).prSFUnit, MDEF_ITEMNAME_DATALENGTH, 0, lngByteSize)
            If lngAns <> 0 Then
                Call zsubLogEvt("EventControl.zfunCreateDataIdSeq: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_DATALENGTH & "result: " & Trim(CStr(lngAns)) & "]", True)
                lngRet = -13
                GoTo ExitFunc
            End If
        Else
            ' ｼﾝｸﾞﾙﾌﾞﾛｯｸはS6F5をｽｷｯﾌﾟしてｽﾃｯﾌﾟ2から開始
            lngSeqStep = 2
        End If
    Else
        ' HSMSでは S6F5をｽｷｯﾌﾟして必ず ｽﾃｯﾌﾟ2から開始
        lngSeqStep = 2
    End If
    
    
    ' ｼｰｹﾝｽを起動状態にｾｯﾄ
    pSEQ.TimerSeq.Limit = (mtypSessionConfig.lngTimerSeq * 1.2)     ' T9設定があれば、その値の2割増しでｼｰｹﾝｽﾀｲﾑｱｳﾄ機能を働かす
    Call pSEQ.StepByIndex(lngSeqStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
    pSEQ.prStep = lngSeqStep
    
    lngRet = lngHndlSeq
    
    
ExitFunc:
    On Error GoTo 0
    Set pVID = Nothing
    Set pRPTID = Nothing
    Set pCEID = Nothing
    Set pDATAID = Nothing
    Set pSFD = Nothing
    Set pSEQ = Nothing
    zfunCreateDataIdSeq = lngRet
Exit Function

ErrFunc:
    lngRet = -1
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunExecReportDefine
' 機  能：ｲﾍﾞﾝﾄﾚﾎﾟｰﾄの定義・削除を実施する
' 引  数：StringListClass : 定義ﾘｽﾄ (空の場合、全削除である)
' 戻り値：Long : DRACK値
' ---------------------------------------------------------------------------
Private Function zfunExecReportDefine(ByRef pReport As StringListClass) As Long

    Dim lngLp       As Long
    Dim lngCt       As Long
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim intFlush    As Integer
    Dim pLine       As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    intFlush = 0
    
    If pReport.Count < 1 Then
        ' 全消去
        
        intFlush = 2
        
        ' CEID-RPTID ﾘﾝｸ削除
        lngLp = 0
        Do While (lngLp < Me.ListCEID.UnitCount)
            lngAns = Me.ListCEID.UnitByIndex(lngLp).RptidDel("")
            If lngAns <> 0 Then
                Call zsubLogEvt("EventControl.zfunExecReportDefine:CEID '" & Me.ListCEID.UnitByIndex(lngLp).strCEID & "'RPTID Link can not be deleted Reason:" & Trim(CStr(lngAns)), True)
                lngRet = 5
                GoTo ExitFunc
            Else
                Call zsubLogEvt("EventControl.zfunExecReportDefine:CEID '" & Me.ListCEID.UnitByIndex(lngLp).strCEID & "'RPTID link deletion complete'")
            End If
            lngLp = lngLp + 1
        Loop
        
        ' RPTIDﾘｽﾄ消去
        lngAns = Me.ListRPTID.RptidDel("")
        If lngAns <> 0 Then
            Call zsubLogEvt("EventControl.zfunExecReportDefine:RPTID cannot be deleted for all reasons: " & Trim(CStr(lngAns)), True)
            lngRet = 5
            GoTo ExitFunc
        End If
    
    Else
    
        lngLp = 0
        Do While (lngLp < pReport.Count)
            pLine.CommaText = pReport.Strings(lngLp)
            
            If pLine.Count <= 1 Then
                ' 指定RPTIDの削除
                intFlush = 2
                lngCt = 0
                Do While (lngCt < Me.ListCEID.UnitCount)
                    If 0 <= Me.ListCEID.UnitByIndex(lngCt).RptidIndex(pLine.Strings(0)) Then
                        lngAns = Me.ListCEID.UnitByIndex(lngCt).RptidDel(pLine.Strings(0))
                        If lngAns <> 0 Then
                            Call zsubLogEvt("EventControl.zfunExecReportDefine:CEID '" & Me.ListCEID.UnitByIndex(lngCt).strCEID & "' RPTID '" & pLine.Strings(0) & "'link can not be deleted Reason: " & Trim(CStr(lngAns)), True)
                            lngRet = 5
                            GoTo ExitFunc
                        Else
                            Call zsubLogEvt("EventControl.zfunExecReportDefine:CEID '" & Me.ListCEID.UnitByIndex(lngCt).strCEID & "' RPTID '" & pLine.Strings(0) & "'link deletion complete'")
                        End If
                    End If
                    lngCt = lngCt + 1
                Loop
            
                ' RPTIDﾘｽﾄ消去
                lngAns = Me.ListRPTID.RptidDel(pLine.Strings(0))
                If lngAns <> 0 Then
                    Call zsubLogEvt("EventControl.zfunExecReportDefine:RPTID cannot be deleted for all reasons: " & Trim(CStr(lngAns)), True)
                    lngRet = 5
                    GoTo ExitFunc
                End If
            Else
                ' RPTID追加とVIDﾘﾝｸ定義
                intFlush = 1
                lngAns = Me.ListRPTID.RptidAdd(pLine.Strings(0))
                If lngAns < 0 Then
                    Call zsubLogEvt("EventControl.zfunExecReportDefine:RPTID '" & pLine.Strings(0) & "'definition not possible reason:" & Trim(CStr(lngAns)), True)
                    lngRet = 5
                    GoTo ExitFunc
                End If
                
                lngCt = 1
                Do While (lngCt < pLine.Count)
                    lngAns = Me.ListRPTID.UnitByRptid(pLine.Strings(0)).VidAdd(pLine.Strings(lngCt))
                    If lngAns < 0 Then
                        Call zsubLogEvt("EventControl.zfunExecReportDefine:RPTID '" & pLine.Strings(0) & "' VID '" & pLine.Strings(lngCt) & "'reason for not adding the link Reason: " & Trim(CStr(lngAns)), True)
                        lngRet = 5
                        GoTo ExitFunc
                    End If
                    lngCt = lngCt + 1
                Loop
            End If
            lngLp = lngLp + 1
        Loop
        
    End If
    
    ' 有効なCEIDﾘｽﾄが変化した場合、更新
    If intFlush <> 0 Then
        
        ' CEIDﾘｽﾄ保存
        If intFlush = 2 Then
            lngAns = Me.ListCEID.SaveToFile(MDEF_CEID_FILE)
            If lngAns <> 0 Then
                ' 保存不可でもﾛｸﾞるだけ
                Call zsubLogEvt("EventControl.zfunExecReportDefine: CEID definition file can not be saved reason: " & Trim(CStr(lngAns)), True)
            End If
            Call g_clsStatusCtrl.ExecUpdateCEID
        End If
        
        ' RPTIDﾘｽﾄ保存
        lngAns = Me.ListRPTID.SaveToFile(MDEF_RPTID_FILE)
        If lngAns <> 0 Then
            ' 保存不可でもﾛｸﾞるだけ
            Call zsubLogEvt("EventControl.zfunExecReportDefine: RPTID definition file can not be saved reason: " & Trim(CStr(lngAns)), True)
        End If
        
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    zfunExecReportDefine = lngRet
Exit Function

ErrFunc:
    lngRet = 5
    Call zsubLogEvt("EventControl.zfunExecReportDefine: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunExecReportEnable
' 機  能：ｲﾍﾞﾝﾄﾚﾎﾟｰﾄのﾘﾝｸ有/無効設定を実施する
' 引  数：Long            : 有効無効ﾌﾗｸﾞ 0:無効 1:有効
'         StringListClass : 定義ﾘｽﾄ (空の場合、不正である)
' 戻り値：Long : ERACK値
' ---------------------------------------------------------------------------
Public Function zfunExecReportEnable(ByVal lngCEED As Long, ByRef pEvent As StringListClass) As Long

    Dim lngLp       As Long
    Dim lngCt       As Long
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim pLine       As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    If pEvent.Count < 1 Then
        ' 不正
        lngRet = 1
        GoTo ExitFunc
    End If
    
    If lngCEED <> 0 And lngCEED <> 1 Then
        ' 不正
        lngRet = 2
        GoTo ExitFunc
    End If
    
    lngLp = 0
    Do While (lngLp < pEvent.Count)
        
        ' 指定CEIDの設定
        If lngCEED = 0 Then
            Me.ListCEID.UnitByCeid(pEvent.Strings(lngLp)).blnEnable = False
        Else
            Me.ListCEID.UnitByCeid(pEvent.Strings(lngLp)).blnEnable = True
        End If
        Call zsubLogEvt("EventControl.zfunExecReportEnable:CEID '" & pEvent.Strings(lngLp) & "'link setting completed'")
        
        lngLp = lngLp + 1
    Loop
    
    ' CEIDﾘｽﾄ保存
    lngAns = Me.ListCEID.SaveToFile(MDEF_CEID_FILE)
    If lngAns <> 0 Then
        ' 保存不可でもﾛｸﾞるだけ
        Call zsubLogEvt("EventControl.zfunExecReportEnable: CEID definition file can not be saved reason: " & Trim(CStr(lngAns)), True)
    End If
    Call g_clsStatusCtrl.ExecUpdateCEID
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    zfunExecReportEnable = lngRet
Exit Function

ErrFunc:
    lngRet = 5
    Call zsubLogEvt("EventControl.zfunExecReportEnable: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunExecReportLink
' 機  能：ｲﾍﾞﾝﾄﾚﾎﾟｰﾄのﾘﾝｸ定義・削除を実施する
' 引  数：StringListClass : 定義ﾘｽﾄ (空の場合、不正である)
' 戻り値：Long : LRACK値
' ---------------------------------------------------------------------------
Private Function zfunExecReportLink(ByRef pEvent As StringListClass) As Long

    Dim lngLp       As Long
    Dim lngCt       As Long
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim pLine       As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    If pEvent.Count < 1 Then
        ' 不正
        lngRet = 2
        GoTo ExitFunc
    End If
    
    
    lngLp = 0
    Do While (lngLp < pEvent.Count)
        pLine.CommaText = pEvent.Strings(lngLp)
        
        If pLine.Count <= 1 Then
            ' 指定CEIDのﾘﾝｸの削除
            lngAns = Me.ListCEID.UnitByCeid(pLine.Strings(0)).RptidDel("")
            If lngAns <> 0 Then
                Call zsubLogEvt("EventControl.zfunExecReportLink:CEID '" & pLine.Strings(0) & "''ink can not be deleted reason: " & Trim(CStr(lngAns)), True)
                lngRet = 5
                GoTo ExitFunc
            Else
                Call zsubLogEvt("EventControl.zfunExecReportLink:CEID '" & pLine.Strings(0) & "'link deletion completed'")
            End If
            
        Else
            ' 指定CEIDのRPTIDﾘﾝｸ定義
            lngCt = 1
            Do While (lngCt < pLine.Count)
                lngAns = Me.ListCEID.UnitByCeid(pLine.Strings(0)).RptidAdd(pLine.Strings(lngCt))
                If lngAns < 0 Then
                    Call zsubLogEvt("EventControl.zfunExecReportLink:CEID '" & pLine.Strings(0) & "' RPTID '" & pLine.Strings(lngCt) & "'reason for adding no link: " & Trim(CStr(lngAns)), True)
                    lngRet = 5
                    GoTo ExitFunc
                End If
                lngCt = lngCt + 1
            Loop
        End If
        lngLp = lngLp + 1
    Loop
    
    ' CEIDﾘｽﾄ保存
    lngAns = Me.ListCEID.SaveToFile(MDEF_CEID_FILE)
    If lngAns <> 0 Then
        ' 保存不可でもﾛｸﾞるだけ
        Call zsubLogEvt("EventControl.zfunExecReportLink: CEID definition file can not be saved reason: " & Trim(CStr(lngAns)), True)
    End If
    Call g_clsStatusCtrl.ExecUpdateCEID
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    zfunExecReportLink = lngRet
Exit Function

ErrFunc:
    lngRet = 5
    Call zsubLogEvt("EventControl.zfunExecReportLink: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSetSFItemLength
' 機  能：指定SFﾕﾆｯﾄの指定ｱｲﾃﾑの文字型の長さを調整
' 引  数：StreamFunctionUnit : SFﾕﾆｯﾄへの参照
'         String             : ｱｲﾃﾑ名
'         Long               : 長さ
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSetSFItemLength(ByRef pSFD As StreamFunctionUnit, _
                                     ByVal strItem As String, _
                                     ByVal lngLen As Long) As Long
    
    Dim lngRet  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If (pSFD Is Nothing) Then
        lngRet = -2 ' 参照不可
        GoTo ExitFunc
    End If
    
    ' 設定
    With pSFD.ListItem.UnitByName(strItem)
        
        If Not .IsString Then
            lngRet = -3 ' 長さは変更できないｱｲﾃﾑ種
            GoTo ExitFunc
        End If
    
        .length = CInt(lngLen)
        
    End With
        
    lngRet = 0

ExitFunc:
    On Error GoTo 0
    zfunSetSFItemLength = lngRet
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
' 関数名：zfunSetSFVarSingle
' 機  能：指定SFﾕﾆｯﾄの指定変数に単一のﾃﾞｰﾀをｾｯﾄ
' 引  数：StreamFunctionUnit : SFﾕﾆｯﾄへの参照
'         String             : 変数名
'         Long               : 変数ｲﾝﾃﾞｯｸｽ
'         Variant            : 変数ﾃﾞｰﾀ
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSetSFVarSingle(ByRef pSFD As StreamFunctionUnit, _
                                    ByVal strVarName As String, _
                                    ByVal lngIndex As Long, _
                                    ByVal vntData As Variant) As Long

    Dim lngRet  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If (pSFD Is Nothing) Then
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' 代入 (変数名の不正や型違い、範囲外などはｴﾗｰでﾄﾗｯﾌﾟしている)
    pSFD.ListVar.UnitByName(strVarName).Value(lngIndex) = vntData
    
    lngRet = 0

ExitFunc:
    On Error GoTo 0
    zfunSetSFVarSingle = lngRet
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
        Case E_ItemMode.eim_F99_Variant: strWork = MDEF_ITEMNAME_VID_VARIANT '  値
        Case Else:                      strWork = ""
    End Select
    
    zfunVidTypeToStr = strWork
    
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunDataidLinkInit
' 機  能：DATAID-CEID-RPTID-VIDのﾘﾝｸ機能を初期化する
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunDataidLinkInit() As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim lngLp   As Long
    Dim lngCt   As Long
    Dim strLog  As String
    Dim pLog    As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    ' VID機能初期化
    lngAns = Me.ListVID.ExecInitialize
    If lngAns <> 0 Then
        Call zsubLogEvt("EventControl.zfunDataidLinkInit: VID initialization exception [" & Trim(CStr(lngAns)) & "]", True)
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' VIDﾘｽﾄﾛｰﾄﾞ
    lngAns = Me.ListVID.LoadFromFile(MDEF_VID_FILE)
    If lngAns <> 0 Then
        Call zsubLogEvt("EventControl.zfunDataidLinkInit: VID list load exception [" & Trim(CStr(lngAns)) & "]", True)
        lngRet = -3
        GoTo ExitFunc
    End If
    
    ' RPTID機能初期化＆ﾘｽﾄﾛｰﾄﾞ
    lngAns = Me.ListRPTID.LoadFromFile(MDEF_RPTID_FILE, Me.ListVID)
    If lngAns <> 0 Then
        Call zsubLogEvt("EventControl.zfunDataidLinkInit: RPTID initialization & list load exception [" & Trim(CStr(lngAns)) & "]", True)
        lngRet = -4
        GoTo ExitFunc
    End If
    
    ' CEID機能初期化＆ﾘｽﾄﾛｰﾄﾞ
    lngAns = Me.ListCEID.LoadFromFile(MDEF_CEID_FILE, Me.ListRPTID)
    If lngAns <> 0 Then
        Call zsubLogEvt("EventControl.zfunDataidLinkInit: CEID initialization and list load exceptions [" & Trim(CStr(lngAns)) & "]", True)
        lngRet = -5
        GoTo ExitFunc
    End If
    
    ' DATAID機能初期化＆ﾘｽﾄﾛｰﾄﾞ
    lngAns = Me.ListDATAID.LoadFromFile(MDEF_DATAID_FILE, Me.ListCEID)
    If lngAns <> 0 Then
        Call zsubLogEvt("EventControl.zfunDataidLinkInit: DATAID initialization & list load exception [" & Trim(CStr(lngAns)) & "]", True)
        lngRet = -6
        GoTo ExitFunc
    End If
    
    Call zsubLogEvt("EventControl.zfunDataidLinkInit: DATAID-CEID-RPTID-VID list loading completed")
    
    ' DATAID内訳ﾛｸﾞ
    Call pLog.Clear
    Call pLog.Add("EventControl.zfunDataidLinkInit: list of link settings for valid DATAID and CEID")
    lngLp = 0
    Do While (lngLp < Me.ListDATAID.UnitCount)
        With Me.ListDATAID.UnitByIndex(lngLp)
            strLog = Format(CLng(.enmDataid), "00") & ":"
            If .CeidCount < 1 Then
                strLog = strLog & "-"
            Else
                lngCt = 0
                strLog = strLog & .CeidName(lngCt)
                lngCt = lngCt + 1
                Do While (lngCt < .CeidCount)
                    strLog = strLog & "." & .CeidName(lngCt)
                    lngCt = lngCt + 1
                Loop
            End If
            Call pLog.Add(strLog)
        End With
        lngLp = lngLp + 1
    Loop
    Call zsubLogEvtEx(pLog)
        
    ' CEID内訳ﾛｸﾞ
    Call pLog.Clear
    Call pLog.Add("EventControl.zfunDataidLinkInit: list of link settings for valid CEID and RPTID")
    lngLp = 0
    Do While (lngLp < Me.ListCEID.UnitCount)
        With Me.ListCEID.UnitByIndex(lngLp)
            strLog = .strCEID & ":"
            If .RptidCount < 1 Then
                strLog = strLog & "-"
            Else
                lngCt = 0
                strLog = strLog & .RptidName(lngCt)
                lngCt = lngCt + 1
                Do While (lngCt < .RptidCount)
                    strLog = strLog & "." & .RptidName(lngCt)
                    lngCt = lngCt + 1
                Loop
            End If
            Call pLog.Add(strLog)
        End With
        lngLp = lngLp + 1
    Loop
    Call zsubLogEvtEx(pLog)
        
    ' RPTID内訳ﾛｸﾞ
    Call pLog.Clear
    Call pLog.Add("EventControl.zfunDataidLinkInit: List of link settings for valid RPTID and VID")
    lngLp = 0
    Do While (lngLp < Me.ListRPTID.UnitCount)
        With Me.ListRPTID.UnitByIndex(lngLp)
            strLog = .strRptid & ":"
            If .VidCount < 1 Then
                strLog = strLog & "-"
            Else
                lngCt = 0
                strLog = strLog & .VidName(lngCt)
                lngCt = lngCt + 1
                Do While (lngCt < .VidCount)
                    strLog = strLog & "." & .VidName(lngCt)
                    lngCt = lngCt + 1
                Loop
            End If
            Call pLog.Add(strLog)
        End With
        lngLp = lngLp + 1
    Loop
    Call zsubLogEvtEx(pLog)
        
    Call zsubLogEvt("EventControl.zfunDataidLinkInit:DATAID-CEID-RPTID-VID link function initialization completed")
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    zfunDataidLinkInit = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call GS_LogError("EventControl.zfunDataidLinkInit:exception", Err.Number, Err.Source, Err.Description)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSetSFDListSingle
' 機  能：指定SFﾕﾆｯﾄの指定ﾀﾞｲﾅﾐｯｸﾘｽﾄの指定ｽﾃｯﾌﾟに単一の値をｾｯﾄ
' 引  数：StreamFunctionUnit : SFﾕﾆｯﾄへの参照
'         String             : ﾀﾞｲﾅﾐｯｸﾘｽﾄ名
'         Long               : ｽﾃｯﾌﾟ
'         Long               : 値
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSetSFDListSingle(ByRef pSFD As StreamFunctionUnit, _
                                      ByVal strDListName As String, _
                                      ByVal lngStep As Long, _
                                      ByVal lngValue As Long) As Long

    Dim lngRet  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If (pSFD Is Nothing) Then
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' ｽﾃｯﾌﾟｾｯﾄ (ﾘｽﾄ名の不正はｴﾗｰでﾄﾗｯﾌﾟしている)
    pSFD.ListDynamic.ListStep(strDListName) = lngStep
    
    ' 値ｾｯﾄ (ﾘｽﾄ名の不正やｽﾃｯﾌﾟ範囲外はｴﾗｰでﾄﾗｯﾌﾟしている)
    pSFD.ListDynamic.ListVal(strDListName, lngStep) = lngValue
    
    lngRet = 0

ExitFunc:
    On Error GoTo 0
    zfunSetSFDListSingle = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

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
' 関数名：zsubLogEvt
' 機  能：ﾛｸﾞ記録をSEMIｺﾝﾄﾛｰﾙｸﾗｽへﾘﾀﾞｲﾚｸﾄする
' 引  数：String  : ﾛｸﾞ文字
'         Boolean : ﾏｰｸﾌﾗｸﾞｵﾌﾟｼｮﾝ
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubLogEvt(ByVal strMsg As String, Optional ByVal blnMark As Boolean = False)

    If Not (g_clsSemiControl Is Nothing) Then
        Call g_clsSemiControl.LogPrint(strMsg, blnMark)
    Else
        Call GS_LogEvt(strMsg, blnMark)
    End If
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLogEvtEx
' 機  能：ﾛｸﾞ記録をSEMIｺﾝﾄﾛｰﾙｸﾗｽへﾘﾀﾞｲﾚｸﾄする
' 引  数：StringListClass : ﾛｸﾞ文字
'         Boolean : ﾏｰｸﾌﾗｸﾞｵﾌﾟｼｮﾝ
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubLogEvtEx(ByRef pList As StringListClass, Optional ByVal blnMark As Boolean = False)

    If Not (g_clsSemiControl Is Nothing) Then
        Call g_clsSemiControl.LogPrintEx(pList, blnMark)
    Else
        Call GS_LogEvtEx(pList, blnMark)
    End If
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqEventReport
' 機  能：ｲﾍﾞﾝﾄﾚﾎﾟｰﾄのｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqEventReport(ByRef lngSeqHandle As Long)

    Dim pSEQ    As MessageSequenceUnit
    Dim pITEM   As ItemUnit
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call zsubLogEvt("EventControl.zsubSeqEventReport: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0, 2
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Or _
                   .prSFUnit.Status = E_SFStatus.est_WaitReply Then
                    ' s6f5 (s6f11) 送信完了
                                        
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Then
                    ' s6F5 (s6f11) 送信失敗
                    Call zsubLogEvt("EventControl.zsubSeqEventReport: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_ReplyTimeOut Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s6f5/f6 (s6f11/f12) ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call zsubLogEvt("EventControl.zsubSeqEventReport: transaction failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
            End With
    
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s6f6 受信完了
                    
                    Set pITEM = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_GRANT6)
                    If (pITEM Is Nothing) Then
                        Call zsubLogEvt("EventControl.zsubSeqEventReport: item reference not available" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_GRANT6, True)
                        lngSeqHandle = -1
                    Else
                        Select Case pITEM.Value
                            Case 0      ' 許可応答 次の会話(s6f11)を送信待機へ
                                pSEQ.prStep = 2
                                Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                            
                            Case 1      ' 再試行応答 (s6f5を再送するようｽﾃｯﾌﾟを巻き戻す)
                                pSEQ.prStep = 0
                                Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                                
                            Case Else   ' その他 (要するにs6f5は受付られない)
                                Call zsubLogEvt("EventControl.zsubSeqEventReport: item value error" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_GRANT6 & "=" & Trim(CStr(pITEM.Value)), True)
                                lngSeqHandle = -1
                        End Select
                    End If
                            
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s6f6 受信失敗
                    Call zsubLogEvt("EventControl.zsubSeqEventReport: receive failed: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
            End With
    
        Case 3
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s6f12 受信完了
                    
                    If pSEQ.StepByIndex(pSEQ.prStep - 1).prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_DATAID).Value = E_EventCtrlDATAID.EquipmentOffLine Then
                        Call g_clsSemiControl.SetControlMode(E_HostControlStatus.ehcs_ModeLocal)
                        g_clsSemiControl.SessionCtrl.Status_LineMode = 0
                    End If
                    
                    lngSeqHandle = -1
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s6f12 受信失敗
                    Call zsubLogEvt("EventControl.zsubSeqEventReport: receive failed: " & .prSFUnit.NameSF, True)
                    
                    If pSEQ.StepByIndex(pSEQ.prStep - 1).prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_DATAID).Value = E_EventCtrlDATAID.EquipmentOffLine Then
                        Call g_clsSemiControl.SetControlMode(E_HostControlStatus.ehcs_ModeLocal)
                        g_clsSemiControl.SessionCtrl.Status_LineMode = 0
                    End If
                    
                    lngSeqHandle = -1
                End If
            End With
    
        Case Else
            Call zsubLogEvt("EventControl.zsubSeqEventReport: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
    
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call zsubLogEvt("EventControl.zsubSeqEventReport: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pITEM = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call zsubLogEvt("EventControl.zsubSeqEventReport: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqEventReportDefine
' 機  能：ｲﾍﾞﾝﾄﾚﾎﾟｰﾄ定義のｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqEventReportDefine(ByRef lngSeqHandle As Long)

    Dim lngLp1      As Long
    Dim lngLp2      As Long
    Dim lngIdx      As Long
    Dim lngAck      As Long
    Dim lngRCount   As Long
    Dim lngVCount   As Long
    Dim lngRPTID    As Long
    Dim lngVid      As Long
    Dim strDataID   As String
    Dim enmAns      As VbMsgBoxResult
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pLog        As New StringListClass
    Dim pReport     As New StringListClass
    Dim pList       As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call zsubLogEvt("EventControl.zsubSeqEventReportDefine: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f33 受信完了
                    
                    ' 以下、受信ｱｲﾃﾑ回収
                    
                    Call pLog.Clear
                    Call pReport.Clear
                    
                    ' DATAID
                    strDataID$ = CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_DATAID).Value)
                    
                    ' 定義RPTID数
                    lngRCount = .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_RptidCount).Value
                    Call pLog.Add("DATAID=" & strDataID$ & " (RPTID LIST数:" & Trim(CStr(lngRCount)) & ")")
                    
                    ' RPTID数繰り返し
                    lngIdx = 0
                    lngLp1 = 0
                    Do While (lngLp1 < lngRCount)
                        
                        Call pList.Clear
                        
                        ' RPTID
                        lngRPTID = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_RPTID).Value(lngLp1)
                        
                        ' 定義VID数
                        lngVCount = .prSFUnit.ListDynamic.ListVal(MDEF_DLISTNAME_VidCount, lngLp1)
                        Call pLog.Add(" RPTID[" & Trim(CStr(lngLp1)) & "]=" & Trim(CStr(lngRPTID)) & " (VID LIST数:" & Trim(CStr(lngVCount)) & ")")
                        
                        Call pList.Add(Trim(CStr(lngRPTID)))
                        
                        ' VID数繰り返し
                        lngLp2 = 0
                        Do While (lngLp2 < lngVCount)
                        
                            ' VID
                            lngVid = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_VID).Value(lngIdx)
                            Call pLog.Add("   VID[" & Trim(CStr(lngLp2)) & "]=" & Trim(CStr(lngVid)))
                            
                            Call pList.Add(Trim(CStr(lngVid)))
                            
                            lngIdx = lngIdx + 1
                            lngLp2 = lngLp2 + 1
                        Loop
                        
                        Call pReport.Add(pList.CommaText)
                        
                        lngLp1 = lngLp1 + 1
                    Loop
                        
                    Call pLog.Insert(0, "EventControl.zsubSeqEventReportDefine:implement report definition")
                    Call zsubLogEvtEx(pLog)
                    
                    ' 以下、各ｱｲﾃﾑﾁｪｯｸ
                    
                    lngAck = 0  ' 0:了解 1:否定(満杯等) 2:無効ﾌｫｰﾏｯﾄ 3:RPTID重複 4:VID未定義 5～:他
                    
                    If lngAck = 0 Then
                        ' fix_op DATAIDに関するﾁｪｯｸが必要ならﾁｪｯｸ結果に応じて以下を有効に
                    End If
                    
                    If lngAck = 0 Then
                        
                        If 0 < pReport.Count Then
                            
                            lngLp1 = 0
                            Do While (lngLp1 < pReport.Count)
                                
                                pList.CommaText = pReport.Strings(lngLp1)
                                lngIdx = pReport.SearchStringsEx(pList.Strings(0), , , 0, 1, True, 1)
                                
                                If 0 <= lngIdx And lngIdx <> lngLp1 Then
                                    Call zsubLogEvt("EventControl.zsubSeqEventReportDefine: the same value exists in RPTID in the reception list [" & pList.Strings(0) & "]", True)
                                    lngAck = 3
                                    Exit Do
                                End If
                                
                                If 1 < pList.Count Then
                                    If Not (Me.ListRPTID.UnitByRptid(pList.Strings(0)) Is Nothing) Then
                                        Call zsubLogEvt("EventControl.zsubSeqEventReportDefine: the RPTID that was about to be defined duplicates the existing RPTID [" & pList.Strings(0) & "]", True)
                                        lngAck = 3
                                        Exit Do
                                        
                                    Else
                                        lngLp2 = 1
                                        Do While (lngLp2 < pList.Count)
                                            If (Me.ListVID.UnitByVID(pList.Strings(lngLp2)) Is Nothing) Then
                                                Call zsubLogEvt("EventControl.zsubSeqEventReportDefine: undefined VID[" & pList.Strings(lngLp2) & "]", True)
                                                lngAck = 4
                                                Exit Do
                                            End If
                                            lngLp2 = lngLp2 + 1
                                        Loop
                                    End If
                                Else
                                    If (Me.ListRPTID.UnitByRptid(pList.Strings(0)) Is Nothing) Then
                                        Call zsubLogEvt("EventControl.zsubSeqEventReportDefine: the RPTID that was about to be deleted is undefined RPTID [" & pList.Strings(0) & "]", True)
                                        lngAck = 2
                                        Exit Do
                                    End If
                                End If
                                
                                lngLp1 = lngLp1 + 1
                            Loop
                        
                        Else
                            ' 全てのDATAIDの抹消（本当に無くなるよ？）
                            Call zsubLogEvt("EventControl.zsubSeqEventReportDefine: request to delete all RPTID")
                                                        
                        End If
                    End If
                                                
                    If lngAck = 0 Then
                        lngAck = zfunExecReportDefine(pReport)
                    End If
                    
                    ' 削除するRPTIDがない場合も削除した状態と同じことにする
                    If lngAck = 2 Then
                        lngAck = 0
                    End If
                            
                    pSEQ.prStep = 1
                    
                    ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                    Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                    If (pSFD Is Nothing) Then
                        Call zsubLogEvt("EventControl.zsubSeqEventReportDefine: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                        lngSeqHandle = -1
                        GoTo ExitProc
                    End If
                    
                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_DRACK).Value = lngAck
                    
                    Set pSFD = Nothing
                    
                    ' s2f34を送信待機へ
                    Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                    
                        
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f33 受信失敗
                    Call zsubLogEvt("EventControl.zsubSeqEventReportDefine: receive failed: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
                
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f34 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f34 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call zsubLogEvt("EventControl.zsubSeqEventReportDefine: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
        
        Case Else
            Call zsubLogEvt("EventControl.zsubSeqEventReportDefine: step state unknown [" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call zsubLogEvt("EventControl.zsubSeqEventReportDefine: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call zsubLogEvt("EventControl.zsubSeqEventReportDefine: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqEventReportEnable
' 機  能：ｲﾍﾞﾝﾄﾚﾎﾟｰﾄﾘﾝｸ定義の有効無効ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqEventReportEnable(ByRef lngSeqHandle As Long)

    Dim lngLp1      As Long
    Dim lngLp2      As Long
    Dim lngIdx      As Long
    Dim lngAck      As Long
    Dim lngCCount   As Long
    Dim lngCeid     As Long
    Dim lngCEED     As Long
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pLog        As New StringListClass
    Dim pEvent      As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call zsubLogEvt("EventControl.zsubSeqEventReportEnable: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f37 受信完了
                    
                    ' 以下、受信ｱｲﾃﾑ回収
                    
                    Call pLog.Clear
                    Call pEvent.Clear
                    
                    ' CEED
                    If .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CEED).Value = False Then
                        lngCEED = 0
                    Else
                        lngCEED = 1
                    End If
                   
                    ' 定義CEID数
                    lngCCount = .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_CeidCount).Value
                    
                    Call pLog.Add(" CEED=" & Trim(CStr(lngCEED)) & " (CEID LIST数:" & Trim(CStr(lngCCount)) & ")")
                    
                    ' CEID数繰り返し
                    lngLp1 = 0
                    Do While (lngLp1 < lngCCount)
                        
                        ' CEID
                        lngCeid = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CEID).Value(lngLp1)
                        Call pLog.Add(" CEID[" & Trim(CStr(lngLp1)) & "]=" & Trim(CStr(lngCeid)))
                        
                        Call pEvent.Add(Trim(CStr(lngCeid)))
                        
                        lngLp1 = lngLp1 + 1
                    Loop
                        
                    Call pLog.Insert(0, "EventControl.zsubSeqEventReportEnable:report link enabled/disabled setting implementation")
                    Call zsubLogEvtEx(pLog)
                    
                    ' 以下、各ｱｲﾃﾑﾁｪｯｸ
                    
                    lngAck = 0  ' 0:了解 1:否定(CEID未定義など) 2～:他
                    
                    If 0 < pEvent.Count Then
                        
                        lngLp1 = 0
                        Do While (lngLp1 < pEvent.Count)
                            
                            lngIdx = pEvent.SearchStrings(pEvent.Strings(lngLp1), True, 1)
                            
                            If 0 <= lngIdx And lngIdx <> lngLp1 Then
                                Call zsubLogEvt("EventControl.zsubSeqEventReportEnable: there are multiple same values in the CEID in the reception list [" & pEvent.Strings(lngLp1) & "]", True)
                                lngAck = 2
                                Exit Do
                            End If
                            
                            If (Me.ListCEID.UnitByCeid(pEvent.Strings(lngLp1)) Is Nothing) Then
                                Call zsubLogEvt("EventControl.zsubSeqEventReportEnable: CEID not defined [" & pEvent.Strings(lngLp1) & "]", True)
                                lngAck = 4
                                Exit Do
                            End If
                            
                            lngLp1 = lngLp1 + 1
                        Loop
                    Else
                        ' L0は全て
                        Call Me.ListCEID.CEIDList(pEvent)
                    End If
                                                
                    If lngAck = 0 Then
                        lngAck = zfunExecReportEnable(lngCEED, pEvent)
                    End If
                            
                            
                    pSEQ.prStep = 1
                    
                    
                    ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                    Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                    If (pSFD Is Nothing) Then
                        Call zsubLogEvt("EventControl.zsubSeqEventReportEnable: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                        lngSeqHandle = -1
                        GoTo ExitProc
                    End If
                    
                    ' Rep. 2016/03/21 by Y.Tanabe ***>
                    'pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERACK).Value = lngAck
                    If lngAck = 0 Then
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERACK).Value = 0
                    Else
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERACK).Value = 1
                    End If
                    ' <***
                    
                    Set pSFD = Nothing
                    
                    ' s2f38を送信待機へ
                    Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                    
                        
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f37 受信失敗
                    Call zsubLogEvt("EventControl.zsubSeqEventReportEnable: reception failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
                
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f38 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f38 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call zsubLogEvt("EventControl.zsubSeqEventReportEnable: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
        
        Case Else
            Call zsubLogEvt("EventControl.zsubSeqEventReportEnable: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call zsubLogEvt("EventControl.zsubSeqEventReportEnable: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call zsubLogEvt("EventControl.zsubSeqEventReportEnable: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqEventReportLink
' 機  能：ｲﾍﾞﾝﾄﾚﾎﾟｰﾄﾘﾝｸ定義のｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqEventReportLink(ByRef lngSeqHandle As Long)

    Dim lngLp1      As Long
    Dim lngLp2      As Long
    Dim lngIdx      As Long
    Dim lngAck      As Long
    Dim lngCCount   As Long
    Dim lngRCount   As Long
    Dim lngCeid     As Long
    Dim lngRPTID    As Long
    Dim strDataID   As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pLog        As New StringListClass
    Dim pEvent      As New StringListClass
    Dim pList       As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call zsubLogEvt("EventControl.zsubSeqEventReportLink: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f35 受信完了
                    
                    ' 以下、受信ｱｲﾃﾑ回収
                    
                    Call pLog.Clear
                    Call pEvent.Clear
                    
                    ' DATAID
                    strDataID = CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_DATAID).Value)
                    
                    ' 定義CEID数
                    lngCCount = .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_CeidCount).Value
                    Call pLog.Add("DATAID=" & strDataID$ & " (CEID LIST数:" & Trim(CStr(lngCCount)) & ")")
                    
                    ' CEID数繰り返し
                    lngIdx = 0
                    lngLp1 = 0
                    Do While (lngLp1 < lngCCount)
                        
                        Call pList.Clear
                        
                        ' CEID
                        lngCeid = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CEID).Value(lngLp1)
                        
                        ' 定義RPTID数
                        lngRCount = .prSFUnit.ListDynamic.ListVal(MDEF_DLISTNAME_RptidCount, lngLp1)
                        Call pLog.Add(" CEID[" & Trim(CStr(lngLp1)) & "]=" & Trim(CStr(lngCeid)) & " (RPTID LIST数:" & Trim(CStr(lngRCount)) & ")")
                        
                        Call pList.Add(Trim(CStr(lngCeid)))
                        
                        ' RPTID数繰り返し
                        lngLp2 = 0
                        Do While (lngLp2 < lngRCount)
                        
                            ' RPTID
                            lngRPTID = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_RPTID).Value(lngIdx)
                            Call pLog.Add("  RPTID[" & Trim(CStr(lngLp2)) & "]=" & Trim(CStr(lngRPTID)))
                            
                            Call pList.Add(Trim(CStr(lngRPTID)))
                            
                            lngIdx = lngIdx + 1
                            lngLp2 = lngLp2 + 1
                        Loop
                        
                        Call pEvent.Add(pList.CommaText)
                        
                        lngLp1 = lngLp1 + 1
                    Loop
                        
                    Call pLog.Insert(0, "EventControl.zsubSeqEventReportLink: report link definition implementation")
                    Call zsubLogEvtEx(pLog)
                    
                    ' 以下、各ｱｲﾃﾑﾁｪｯｸ
                    
                    lngAck = 0  ' 0:了解 1:否定(満杯等) 2:無効ﾌｫｰﾏｯﾄ 3:CEID重複 4:CEID未定義 5:RPTID未定義 6～:他
                    
                    If lngAck = 0 Then
                        ' fix_op DATAIDに関するﾁｪｯｸが必要ならﾁｪｯｸ結果に応じて以下を有効に
                    End If
                    
                    If lngAck = 0 Then
                        
                        If 0 < pEvent.Count Then
                            
                            lngLp1 = 0
                            Do While (lngLp1 < pEvent.Count)
                                
                                pList.CommaText = pEvent.Strings(lngLp1)
                                lngIdx = pEvent.SearchStringsEx(pList.Strings(0), , , 0, 1, True, 1)
                                
                                If 0 <= lngIdx And lngIdx <> lngLp1 Then
                                    Call zsubLogEvt("EventControl.zsubSeqEventReportLink: there are multiple same values in the CEID in the reception list [" & pList.Strings(0) & "]", True)
                                    lngAck = 3
                                    Exit Do
                                End If
                                
                                If (Me.ListCEID.UnitByCeid(pList.Strings(0)) Is Nothing) Then
                                    Call zsubLogEvt("EventControl.zsubSeqEventReportLink: CEID not defined [" & pList.Strings(0) & "]", True)
                                    lngAck = 4
                                    Exit Do
                                End If
                                
                                If 1 < pList.Count Then
                                    If 0 < Me.ListCEID.UnitByCeid(pList.Strings(0)).RptidCount Then
                                        Call zsubLogEvt("EventControl.zsubSeqEventReportLink: the CEID link you tried to define has already been defined [" & pList.Strings(0) & "]", True)
                                        lngAck = 3
                                        Exit Do
                                    Else
                                        lngLp2 = 1
                                        Do While (lngLp2 < pList.Count)
                                            If (Me.ListRPTID.UnitByRptid(pList.Strings(lngLp2)) Is Nothing) Then
                                                Call zsubLogEvt("EventControl.zsubSeqEventReportLink: undefined RPTID [" & pList.Strings(lngLp2) & "]", True)
                                                lngAck = 5
                                                Exit Do
                                            End If
                                            lngLp2 = lngLp2 + 1
                                        Loop
                                    End If
                                End If
                                
                                lngLp1 = lngLp1 + 1
                            Loop
                            
                        Else
                            ' CEIDﾘｽﾄ数が0の場合 (それは無効ﾌｫｰﾏｯﾄ)
                            lngAck = 2
                        End If
                    End If
                                                
                    If lngAck = 0 Then
                        lngAck = zfunExecReportLink(pEvent)
                    End If
                            
                            
                    pSEQ.prStep = 1
                    
                    ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                    Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                    If (pSFD Is Nothing) Then
                        Call zsubLogEvt("EventControl.zsubSeqEventReportLink: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                        lngSeqHandle = -1
                        GoTo ExitProc
                    End If
                    
                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_LRACK).Value = lngAck
                    
                    Set pSFD = Nothing
                    
                    ' s2f36を送信待機へ
                    Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                    
                        
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f35 受信失敗
                    Call zsubLogEvt("EventControl.zsubSeqEventReportLink: receive failed: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
                
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f36 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f36 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call zsubLogEvt("EventControl.zsubSeqEventReportLink: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
        
        Case Else
            Call zsubLogEvt("EventControl.zsubSeqEventReportLink: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call zsubLogEvt("EventControl.zsubSeqEventReportLink: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call zsubLogEvt("EventControl.zsubSeqEventReportLink: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqEventReportRequest
' 機  能：ｲﾍﾞﾝﾄﾚﾎﾟｰﾄﾘﾝｸに従った報告の要求ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqEventReportRequest(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim lngAck      As Long
    Dim lngIdx      As Long
    Dim lngVar      As Long
    Dim lngVar1     As Long
    Dim lngVar2     As Long
    Dim lngList1    As Long
    Dim lngList2    As Long
    Dim lngRCT      As Long
    Dim lngVCT      As Long
    Dim lngCeid     As Long
    Dim strDataID   As String
    Dim strItem     As String
    Dim pCEID       As CeidUnit
    Dim pRPTID      As RptidUnit
    Dim pVID        As VidUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pStruct     As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s6f15 受信完了
                    
                    lngAck = 0
                    
                    ' CEID
                    lngCeid = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CEID).Value
                    
                    ' DATAIDﾕﾆｯﾄからCEIDﾕﾆｯﾄを参照
                    Set pCEID = Me.ListCEID.UnitByCeid(Trim(CStr(lngCeid)))
                    If (pCEID Is Nothing) Then
                        lngAck = 1
                        Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: invalid CEID'" & Trim(CStr(lngCeid)) & "'", True)
                    Else
                        lngAck = 0
                        Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: request CEID'" & Trim(CStr(lngCeid)) & "'")
                    End If
                    
                    
                    pSEQ.prStep = 1
                    
                    ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                    Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                    If (pSFD Is Nothing) Then
                        Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                        lngSeqHandle = -1
                        GoTo ExitProc
                    End If
                                        
                    ' 以下、s6f16生成
                    With pStruct
                    
                        Call .Clear
                                            
                        ' L.3
                        Call .Add("L.3 {")
                        
                        ' 1,<DATAID>
                        Call .Add("  1,<" & MDEF_ITEMNAME_DATAID & ">")
                        
                        ' 2,<CEID>
                        Call .Add("  2,<" & MDEF_ITEMNAME_CEID & ">")
                        lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_CEID, 0, lngCeid)
                        If lngAns = 0 Then
                            strDataID$ = GetDataIDString(lngCeid&)
                            lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_DATAID, 0, CLng("0" & Trim$(strDataID$)))
                            If lngAns <> 0 Then
                                Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_DATAID & "result: " & Trim(CStr(lngAns)) & "]", True)
                                GoTo ExitFunc
                            End If
                        Else
                            Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD item set error [SFD:" & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_CEID & "result: " & Trim(CStr(lngAns)) & "]", True)
                            GoTo ExitFunc
                        End If
                        
                        ' 3,L.RPTID数
                        If lngAck <> 0 Then
                            Call .Add("  3,L.0 {")
                            Call .Add("    }")
                        Else
                            ' 3,L.RPTID数
                            Call .Add("  3,L." & Trim(CStr(pCEID.RptidCount)) & " {")
                            
                            If pCEID.RptidCount > 1 Then
                                Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_RPTID).Resize(pCEID.RptidCount)
                            End If
                            
                            lngRCT = 0
                            Do While (lngRCT < pCEID.RptidCount)
                            
                                ' RPTIDｲﾝﾃﾞｯｸｽ,L.2
                                Call .Add("      " & Trim(CStr(lngRCT + 1)) & ",L.2 {")
                                
                                Set pRPTID = Me.ListRPTID.UnitByRptid(pCEID.RptidName(lngRCT))
                                
                                ' 1,<RPTID[RPTIDｲﾝﾃﾞｯｸｽ]>
                                Call .Add("          1,<" & MDEF_ITEMNAME_RPTID & "[" & Trim(CStr(lngRCT)) & "]>")
                                lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_RPTID, lngRCT, pOpal.CLngDef(pRPTID.strRptid))
                                If lngAns <> 0 Then
                                    Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_RPTID & "result:" & Trim(CStr(lngAns)) & "]", True)
                                    GoTo ExitFunc
                                End If
                                
                                ' 2,L.VID数
                                Call .Add("          2,L." & Trim(CStr(pRPTID.VidCount)) & " {")
                                
                                lngVCT = 0
                                Do While (lngVCT < pRPTID.VidCount)
                                
                                    Set pVID = Me.ListVID.UnitByVID(pRPTID.VidName(lngVCT))
                                
                                    strItem = zfunVidTypeToStr(pVID.Unit.ItemMode)
                                    If strItem = "" Then
                                        ' 未知のｱｲﾃﾑﾀｲﾌﾟ
                                        Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD unknown item type [SFD: " & pSFD.NameSF & " ITEM:" & pVID.strVName, True)
                                        GoTo ExitFunc
                                    End If
                                
                                    If pVID.Unit.IsString Then
                                        ' ｱｲﾃﾑ長を示す文字をFix
                                        strItem = Replace(strItem, "*", Trim(CStr(pVID.Unit.length)), , , vbTextCompare)
                                    End If
                                    
                                    ' ｱｲﾃﾑ配列数をFix
                                    lngAns = zfunSetSFItemArray(pSFD, strItem, pVID.Unit.Count, lngIdx)
                                    If lngAns <> 0 Then
                                        Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD item array number set abnormality [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                        GoTo ExitFunc
                                    End If
                                
                                    If 0 < pVID.lngList Then
                                        
                                        If pVID.Unit.LengthZero Then
                                            ' VIDｲﾝﾃﾞｯｸｽ,L.ITEM配列数
                                            Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L.0 {")
                                            Call .Add("   }")
                                        
                                        Else
                                            ' Listの2階層目がある場合
                                            If pVID.lngList > 1 Then
                                            
                                                lngList2 = pVID.lngList
                                                lngList1 = pVID.Unit.Count \ lngList2
                                                 
                                                ' VIDｲﾝﾃﾞｯｸｽ,L.ITEM配列数
                                                Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L." & Trim(CStr(lngList1)) & " {")
                                                                                        
                                                lngVar& = 0
                                                lngVar1& = 0
                                                Do While (lngVar1 < lngList1)
                                                    ' VIDｲﾝﾃﾞｯｸｽ,L.ITEM配列数
                                                    Call .Add("              " & Trim(CStr(lngVar1& + 1)) & ",L." & Trim(CStr(lngList2)) & " {")
                                                    
                                                    lngVar2& = 0
                                                    Do While (lngVar2 < lngList2)
                                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                                        Call .Add("                 " & Trim(CStr(lngVar2 + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx + lngVar - 1&)) & "]>")
                                                        lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx + lngVar - 1&, pVID.Unit.Value(lngVar))
                                                        If lngAns <> 0 Then
                                                            Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                                            GoTo ExitFunc
                                                        End If
                
                                                        lngVar2& = lngVar2& + 1
                                                        lngVar = lngVar + 1
                                                    Loop
                                                    Call .Add("                  }")
                                                    lngVar1& = lngVar1& + 1
                                                Loop
                                                Call .Add("                }")
                                            
                                            ' Listが1階層のみの場合
                                            Else
                                        
                                                ' VIDｲﾝﾃﾞｯｸｽ,L.ITEM配列数
                                                Call .Add("              " & Trim(CStr(lngVCT + 1)) & ",L." & Trim(CStr(pVID.Unit.Count)) & " {")
                                                  
                                                lngVar = 0
                                                Do While (lngVar < pVID.Unit.Count)
                                                      
                                                    ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                                    Call .Add("                  " & Trim(CStr(lngVar + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx + lngVar - 1&)) & "]>")
                                                    lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx + lngVar - 1&, pVID.Unit.Value(lngVar))
                                                    If lngAns <> 0 Then
                                                        Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result:" & Trim(CStr(lngAns)) & "]", True)
                                                        GoTo ExitFunc
                                                    End If
                                                    lngVar = lngVar + 1
                                                Loop
                                                Call .Add("                }")
                                                
                                            End If
                                        End If
                                    Else
                                    
                                        ' VIDｲﾝﾃﾞｯｸｽ,<ITEM[0固定]>
                                        Call .Add("              " & Trim(CStr(lngVCT + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, pVID.Unit.Value)
                                        If lngAns <> 0 Then
                                            Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                            GoTo ExitFunc
                                        End If
                                    End If
                                
                                    Set pVID = Nothing
                                    lngVCT = lngVCT + 1
                                
                                Loop
                                Call .Add("            }")
                                Call .Add("        }")
                                
                                Set pRPTID = Nothing
                                lngRCT = lngRCT + 1
                            Loop
                            Call .Add("    }")
                        
                        End If
                        Call .Add("    }")
                        
                    End With
                            
                    
                    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝへｽﾄﾗｸﾁｬの登録
                    lngAns = pSFD.ExecDynamicStruct(pStruct)
                    If lngAns <> 0 Then
                        Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD dynamic structure definition abnormality [SFD: " & pSFD.NameSF & "result: " & Trim(CStr(lngAns)) & "]", True)
                        GoTo ExitFunc
                    End If
                    
                    
                    Set pSFD = Nothing
                    
                    ' s6f16を送信待機へ
                    Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                    
                        
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s6f15 受信失敗
                    Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: reception failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
                
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s6f16 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s6f16 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
        
        Case Else
            Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: unknown step state [" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pVID = Nothing
    Set pRPTID = Nothing
    Set pCEID = Nothing
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqIndividualReportRequest
' 機  能：個別レポートの要求ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqIndividualReportRequest(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim lngAck      As Long
    Dim lngIdx      As Long
    Dim lngVar      As Long
    Dim lngVar1     As Long
    Dim lngVar2     As Long
    Dim lngList1    As Long
    Dim lngList2    As Long
    Dim lngRCT      As Long
    Dim lngVCT      As Long
    Dim strItem     As String
    Dim pRPTID      As RptidUnit
    Dim pVID        As VidUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pStruct     As New StringListClass
    
    Dim lngRPTID    As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call zsubLogEvt("EventControl.zsubSeqIndividualReportRequest: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s6f19 受信完了
                    
                    lngAck = 0
                                                            
                    ' RPTID
                    lngRPTID = CLng(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_RPTID).Value)
                    
                    Set pRPTID = Me.ListRPTID.UnitByRptid(CStr(lngRPTID))
                    If (pRPTID Is Nothing) Then
                        lngAck = 1
                        Call zsubLogEvt("EventControl.zsubSeqIndividualReportRequest: invalid RPTID '" & Trim(CStr(lngRPTID)) & "'", True)
                    Else
                        lngAck = 0
                        Call zsubLogEvt("EventControl.zsubSeqIndividualReportRequest: request RPTID '" & Trim(CStr(lngRPTID)) & "'")
                    End If
                    
                    pSEQ.prStep = 1
                    
                    ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                    Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                    If (pSFD Is Nothing) Then
                        Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                        lngSeqHandle = -1
                        GoTo ExitProc
                    End If
                                        
                    ' 以下、s6f20生成
                    With pStruct
                    
                        Call .Clear
                        
                        ' RPTIDが異常な場合
                        If lngAck <> 0 Then
                            Call .Add("L.0 {")
                            Call .Add("    }")
                        
                        ' RPTIDが正常な場合
                        Else
                            Call .Add("L." & Trim(CStr(pRPTID.VidCount)) & " {")
                            
                            lngVCT = 0
                            Do While (lngVCT < pRPTID.VidCount)
                            
                                Set pVID = Me.ListVID.UnitByVID(pRPTID.VidName(lngVCT))
                                
                                strItem = zfunVidTypeToStr(pVID.Unit.ItemMode)
                                If strItem = "" Then
                                    ' 未知のｱｲﾃﾑﾀｲﾌﾟ
                                    Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD unknown item type [SFD: " & pSFD.NameSF & " ITEM:" & pVID.strVName, True)
                                    GoTo ExitFunc
                                End If
                            
                                If pVID.Unit.IsString Then
                                    ' ｱｲﾃﾑ長を示す文字をFix
                                    strItem = Replace(strItem, "*", Trim(CStr(pVID.Unit.length)), , , vbTextCompare)
                                End If
                                
                                ' ｱｲﾃﾑ配列数をFix
                                lngAns = zfunSetSFItemArray(pSFD, strItem, pVID.Unit.Count, lngIdx)
                                If lngAns <> 0 Then
                                    Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD item array number set abnormality [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                    GoTo ExitFunc
                                End If
                                                            
                                                              
                                If 0 < pVID.lngList Then
                                
                                    If pVID.Unit.LengthZero Then
                                        ' VIDｲﾝﾃﾞｯｸｽ,L.ITEM配列数
                                        Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L.0 {")
                                        Call .Add("   }")
                                    
                                    Else
                                        ' Listの2階層目がある場合
                                        If pVID.lngList > 1 Then
                                        
                                            lngList2 = pVID.lngList
                                            lngList1 = pVID.Unit.Count \ lngList2
                                             
                                            ' VIDｲﾝﾃﾞｯｸｽ,L.ITEM配列数
                                            Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L." & Trim(CStr(lngList1)) & " {")
                                                                                    
                                            lngVar& = 0
                                            lngVar1& = 0
                                            Do While (lngVar1 < lngList1)
                                                ' VIDｲﾝﾃﾞｯｸｽ,L.ITEM配列数
                                                Call .Add("       " & Trim(CStr(lngVar1& + 1)) & ",L." & Trim(CStr(lngList2)) & " {")
                                                
                                                lngVar2& = 0
                                                Do While (lngVar2 < lngList2)
                                                    ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                                    Call .Add("       " & Trim(CStr(lngVar2 + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx + lngVar - 1&)) & "]>")
                                                    lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx + lngVar - 1&, pVID.Unit.Value(lngVar))
                                                    If lngAns <> 0 Then
                                                        Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result:" & Trim(CStr(lngAns)) & "]", True)
                                                        GoTo ExitFunc
                                                    End If
            
                                                    lngVar2& = lngVar2& + 1
                                                    lngVar = lngVar + 1
                                                Loop
                                                Call .Add("        }")
                                                lngVar1& = lngVar1& + 1
                                            Loop
                                            Call .Add("    }")
                                        
                                        ' Listが1階層のみの場合
                                        Else
                                            
                                            ' VIDｲﾝﾃﾞｯｸｽ,L.ITEM配列数
                                            Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L." & Trim(CStr(pVID.Unit.Count)) & " {")
                                              
                                            lngVar = 0
                                            Do While (lngVar < pVID.Unit.Count)
                                                  
                                                ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                                Call .Add("                  " & Trim(CStr(lngVar + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx + lngVar - 1&)) & "]>")
                                                lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx + lngVar - 1&, pVID.Unit.Value(lngVar))
                                                If lngAns <> 0 Then
                                                    Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result:" & Trim(CStr(lngAns)) & "]", True)
                                                    GoTo ExitFunc
                                                End If
                                                lngVar = lngVar + 1
                                            Loop
                                            Call .Add("   }")
                                            
                                        End If
                                    End If

                                Else
                                
                                    ' VIDｲﾝﾃﾞｯｸｽ,<ITEM[0固定]>
                                    Call .Add("              " & Trim(CStr(lngVCT + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                    lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, pVID.Unit.Value)
                                    If lngAns <> 0 Then
                                        Call zsubLogEvt("EventControl.zsubSeqEventReportRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result:" & Trim(CStr(lngAns)) & "]", True)
                                        GoTo ExitFunc
                                    End If
                                End If
                            
                                Set pVID = Nothing
                                lngVCT = lngVCT + 1
                            
                            Loop
                            Call .Add("}")
                            
                            Set pRPTID = Nothing
                        
                        End If
                        
                    End With
                    
                    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝへｽﾄﾗｸﾁｬの登録
                    lngAns = pSFD.ExecDynamicStruct(pStruct)
                    If lngAns <> 0 Then
                        Call zsubLogEvt("EventControl.zsubSeqIndividualReportRequest: SFD dynamic structure definition abnormality [SFD: " & pSFD.NameSF & "result:" & Trim(CStr(lngAns)) & "]", True)
                        GoTo ExitFunc
                    End If
                    
                    
                    Set pSFD = Nothing
                    
                    ' s6f20を送信待機へ
                    Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                    
                        
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s6f19 受信失敗
                    Call zsubLogEvt("EventControl.zsubSeqIndividualReportRequest: receive failed: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
                
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s6f20 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s6f20 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call zsubLogEvt("EventControl.zsubSeqIndividualReportRequest: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
        
        Case Else
            Call zsubLogEvt("EventControl.zsubSeqIndividualReportRequest: unknown step state [" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call zsubLogEvt("EventControl.zsubSeqIndividualReportRequest: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pVID = Nothing
    Set pRPTID = Nothing
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call zsubLogEvt("EventControl.zsubSeqIndividualReportRequest: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqHostMultiBlock
' 機  能：HOST主導のﾏﾙﾁﾌﾞﾛｯｸ要求ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqHostMultiBlock(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("EventControl.zsubSeqHostMultiBlock: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("EventControl.zsubSeqHostMultiBlock: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s2f39 受信完了
                        
                        
                        pSEQ.prStep = 1
                        
                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("EventControl.zsubSeqHostMultiBlock: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        ' ｱｲﾃﾑﾃﾞｰﾀの代入
                        ' fix_op s2f40のGRANTを拒否応答とする理由(DATAID,DATALENGTHの内容？)があれば、ここでｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_GRANT).Value = 0
                        
                        Set pSFD = Nothing
                        
                        ' s2f40を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        
                            
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s2f39 受信失敗
                        Call g_clsSemiControl.LogPrint("EventControl.zsubSeqHostMultiBlock: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    End If
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f40 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f40 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("EventControl.zsubSeqHostMultiBlock: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("EventControl.zsubSeqHostMultiBlock: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("EventControl.zsubSeqHostMultiBlock: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call zsubLogEvt("EventControl.zsubSeqHostMultiBlock: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_ControlState
' 機  能：コントロール状態変更イベント通知
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_ControlState(ByVal intCTLSM As Integer)
    
    Select Case intCTLSM%
    Case 1:     Call SetHostEvent(E_EventCtrlDATAID.EquipmentOffLine)
    Case 2:     Call SetHostEvent(E_EventCtrlDATAID.ControlStateLocal)
    Case 3:     Call SetHostEvent(E_EventCtrlDATAID.ControlStateRemote)
    End Select
    
End Sub
' Ins. 2015/10/01 by T.Yamashita ===> ' 20210514 allen add
' ---------------------------------------------------------------------------
' 関数名：zsubSeqDataVarListRequest
' 機  能：装置ﾃﾞｰﾀ変数ﾘｽﾄ報告ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqDataVarListRequest(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim lngVCT      As Long
    Dim lngVar      As Long
    Dim lngIdx      As Long
    Dim strItem     As String
    Dim pVID        As VidUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pStruct     As New StringListClass

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqDataVarListRequest:Unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    ' ｲﾍﾞﾝﾄ推移処理


    Select Case pSEQ.prStep
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqDataVarListRequest:Sequence invalid " & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s1f21 受信完了
                        If 0 < .prSFUnit.ListVar.UnitByName(MDEF_DLISTNAME_VidCount).Value Then
                            lngLp = 0
                            Do While (lngLp < .prSFUnit.ListVar.UnitByName(MDEF_DLISTNAME_VidCount).Value)
                                Call pStruct.Add(Trim(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_VID).Value(lngLp))))
                                lngLp = lngLp + 1
                            Loop
                        Else
                            Call FmclsListVID.DvidList(pStruct)
                        End If
                        
                        pSEQ.prStep = 1
                        
                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqDataVarListRequest:SFD reference not possible " & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        ' ﾘｽﾄ数の設定(とｱｲﾃﾑ配列の設定と代入)
                        If pStruct.Count < 1 Then
                            pSFD.ListVar.UnitByName(MDEF_DLISTNAME_VidCount).Value = 0
                        Else
                            pSFD.ListVar.UnitByName(MDEF_DLISTNAME_VidCount).Value = pStruct.Count
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_VID).Resize(pStruct.Count)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_VIDNAME).Resize(pStruct.Count)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_UNITS).Resize(pStruct.Count)
                        
                            ' ｱｲﾃﾑﾃﾞｰﾀの代入
                            lngLp = 0
                            Do While (lngLp < pStruct.Count)
                                ' VIDがない場合
                                If (FmclsListVID.UnitByDVID(pStruct.Strings(lngLp)) Is Nothing) Then
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_VID).Value(lngLp) = pOpal.CLngDef(pStruct.Strings(lngLp), -1)
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_VIDNAME).Value(lngLp) = ""
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_UNITS).Value(lngLp) = ""
                                    
                                    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqDataVarListRequest:Invalid VID detection " & pSEQ.Name & "." & pStruct.Strings(lngLp), True)
                                
                                ' VIDがある場合
                                Else
                                    Set pVID = FmclsListVID.UnitByDVID(pStruct.Strings(lngLp))
                    
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_VID).Value(lngLp) = CLng(pVID.strVid)
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_VIDNAME).Value(lngLp) = pVID.strVName
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_UNITS).Value(lngLp) = pVID.strUnits
                            
                                    Set pVID = Nothing
                                End If
                                lngLp = lngLp + 1
                            Loop
                        End If
            
                        Set pSFD = Nothing
                        
                        ' s1f22を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s1f21 受信失敗
                        Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqDataVarListRequest:Reception failure:" & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    End If
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s1f22 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f22 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqDataVarListRequest:Sending failed :" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqDataVarListRequest:Unknown step state [" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqDataVarListRequest:Sequence complete [" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pVID = Nothing
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqDataVarListRequest:exception [" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqCollectionEventListRequest
' 機  能：ｲﾍﾞﾝﾄﾚﾎﾟｰﾄﾘﾝｸに従った報告の要求ｼｰｹﾝｽを処理する


' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqCollectionEventListRequest(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim lngAck      As Long
    Dim lngIdx1     As Long
    Dim lngIdx2     As Long
    Dim lngIdx3     As Long
    Dim lngVar      As Long
    Dim lngVar1     As Long
    Dim lngVar2     As Long
    Dim lngRCT      As Long
    Dim lngVCT      As Long
    Dim lngDATAID   As Long
    Dim lngCeid     As Long
    Dim lngList1    As Long
    Dim lngList2    As Long
    Dim lngLength   As Long
    Dim lngCount    As Long
    Dim lngVid      As Long
    Dim strItem     As String
    Dim strDataID   As String
    Dim pCEID       As CeidUnit
    Dim pRPTID      As RptidUnit
    Dim pVID        As VidUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pStruct     As New StringListClass
    Dim pVidList    As New StringListClass
    Dim pCeidList   As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:Unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    ' ｲﾍﾞﾝﾄ推移処理


    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s1f23 受信完了
                    lngAck = 0
                        
                    pSEQ.prStep = 1
                    
                    ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                    Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                    If (pSFD Is Nothing) Then
                        Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:SFD reference not possible " & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                        lngSeqHandle = -1
                        GoTo ExitProc
                    End If
                    
                    ' CEID
                    If 0 < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_CeidCount).Value Then
                            
                        For lngLp = 0 To .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_CeidCount).Value - 1
                            Call pCeidList.Add(Trim(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CEID).Value(lngLp&))))
                        Next
                    Else
                        Call FmclsListCEID.CEIDList(pCeidList)
                    End If
                    
                    lngLength = pCeidList.Count
                    ' 以下、s1f24生成
                    With pStruct
                        Call .Clear
        
                        ' L.CEID数
                        Call .Add("L." & Trim(CStr(lngLength&)) & " {")
                    End With
                    For lngCount& = 0 To lngLength - 1
                    
                        lngCeid = pOpal.CLngDef(pCeidList.Strings(lngCount), -1)
                    
                        ' DATAIDﾕﾆｯﾄからCEIDﾕﾆｯﾄを参照
                        Set pCEID = Me.ListCEID.UnitByCeid(Trim(CStr(lngCeid)))
                        If (pCEID Is Nothing) Then
                            lngAck = 1
                            Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:Invalid CEID '" & Trim(CStr(lngCeid)) & "'", True)
                        Else
                            lngAck = 0
                            Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:request CEID '" & Trim(CStr(lngCeid)) & "'")
                        End If
        
                        ' fix_op 報告前にDVID値を初期化しない場合、以下の条件を有効に
                        If False Then
                            Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:DV value initialization omitted")
                        End If
                    
                        With pStruct
    
                            ' L.3
                            Call .Add("  " & CStr(lngCount& + 1) & ",L.3 {")
                            
                            ' 1,<CEID>
                            Call .Add("    1,<" & MDEF_ITEMNAME_CEID & "[" & Trim(CStr(lngCount&)) & "]>")
                            lngAns = zfunSetSFItemArray(pSFD, MDEF_ITEMNAME_CEID, 1, lngIdx1)
                            If lngAns <> 0 Then
                                Call zsubLogEvt("EventControl.zsubSeqEventReportRequest:SFD item array number set abnormality [SFD:" & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_CEID & " result:" & Trim(CStr(lngAns)) & "]", True)
                                GoTo ExitFunc
                            End If
                            lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_CEID, lngCount&, lngCeid)
                            If lngAns <> 0 Then
                                Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:SFD item set error [SFD:" & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_CEID & " result:" & Trim(CStr(lngAns)) & "]", True)
                                GoTo ExitFunc
                            End If
                            
                            If lngAck <> 0 Then
                                'Ackが0以外のときはCEIDが存在しない
                                ' 2,<CENAME>
                                Call .Add("    2,<" & MDEF_ITEMNAME_CEIDNAME & "[" & Trim(CStr(lngCount&)) & "]>")
                                lngAns = zfunSetSFItemArray(pSFD, MDEF_ITEMNAME_CEIDNAME, 1, lngIdx2)
                                If lngAns <> 0 Then
                                    Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:SFD item array number set abnormality [SFD:" & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_DATAID & " result :" & Trim(CStr(lngAns)) & "]", True)
                                    GoTo ExitFunc
                                End If
                                lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_CEIDNAME, lngCount&, "")
                                If lngAns <> 0 Then
                                    Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:SFD item set error [SFD:" & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_DATAID & " result :" & Trim(CStr(lngAns)) & "]", True)
                                    GoTo ExitFunc
                                End If
                                ' VID
                                Call .Add("    3,L.0 {")
                                Call .Add("    }")
                                
                            Else
                                ' 2,<CENAME>
                                Call .Add("    2,<" & MDEF_ITEMNAME_CEIDNAME & "[" & Trim(CStr(lngCount&)) & "]>")
                                strDataID$ = GetDataIDString(lngCeid&)
                                lngAns = zfunSetSFItemArray(pSFD, MDEF_ITEMNAME_CEIDNAME, 1, lngIdx2)
                                If lngAns <> 0 Then
                                    Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:SFD item array number set abnormality [SFD:" & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_DATAID & " result :" & Trim(CStr(lngAns)) & "]", True)
                                    GoTo ExitFunc
                                End If
                                lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_CEIDNAME, lngCount&, Trim$(ListDATAID.UnitByDataid(lngCeid&).CeidTitleName$))
                                If lngAns <> 0 Then
                                    Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:SFD item set error [SFD:" & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_DATAID & " result :" & Trim(CStr(lngAns)) & "]", True)
                                    GoTo ExitFunc
                                End If
                                ' VID
                                Call pVidList.Clear
                                
                                lngVCT = 0&
                                'CEIDに紐ついているVIDをstrVidListにセットする
                                For lngLp& = 0 To pCEID.RptidCount - 1
                                    'CEIDに紐付いているRPTIDを取得する
                                    Set pRPTID = Me.ListRPTID.UnitByRptid(pCEID.RptidName(lngLp&))
                                    If (pRPTID Is Nothing) = False Then
                                        'RPTIDが存在したら処理を行う
                                        For lngVar& = 0 To pRPTID.VidCount - 1
                                            'RPTIDに紐付いているVIDを取得する
                                            Set pVID = Me.ListVID.UnitByVID(pRPTID.VidName(lngVar&))
                                            If (pVID Is Nothing) = False Then
                                                'VIDが存在したら処理を行う
                                                If pVidList.SearchStrings(pVID.strVid$) = -1 Then
                                                    Call pVidList.Add(pVID.strVid$)
                                                    If lngAns <> 0 Then
                                                        GoTo ExitFunc
                                                    End If
                                                    lngVCT& = lngVCT& + 1&
                                                End If
                                            End If
                                        Next
                                    End If
                                Next
                                '昇順でソートする
                                Call pVidList.Sort
                                
                                Call .Add("    3,L." & Trim(CStr(lngVCT&)) & " {")
                                'strVidList
                                For lngLp& = 0 To lngVCT - 1
                                    Call .Add("      " & CStr(lngLp& + 1) & ",<" & MDEF_ITEMNAME_VID_USInt4 & "[" & Trim(CStr(lngVid& + lngLp&)) & "]>")
                                    ' ｱｲﾃﾑ配列数をFix
                                    lngAns = zfunSetSFItemArray(pSFD, MDEF_ITEMNAME_VID_USInt4, 1, lngIdx3)
                                    If lngAns <> 0 Then
                                        Call zsubLogEvt("EventControl.zsubSeqEventReportRequest:SFD item array number set abnormality [SFD:" & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_VID_USInt4 & " 結果:" & Trim(CStr(lngAns)) & "]", True)
                                        GoTo ExitFunc
                                    End If
                                    lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_VID_USInt4, lngVid& + lngLp&, CLng("0" & Trim$(pVidList.Strings(lngLp&))))
                                    If lngAns <> 0 Then
                                        GoTo ExitFunc
                                    End If
                                Next
                                'ここまでのVID数を集計する
                                lngVid = lngVid + lngVCT&
                                Call .Add("    }")
                            End If
                        
                            Call .Add("  }")
                        End With
                    Next
                    
                    Call pStruct.Add("}")
                                                
                    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝへｽﾄﾗｸﾁｬの登録
                    lngAns = pSFD.ExecDynamicStruct(pStruct)
                    If lngAns <> 0 Then
                        Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:SFD dynamic structure definition abnormality [SFD:" & pSFD.NameSF & " 結果:" & Trim(CStr(lngAns)) & "]", True)
                        GoTo ExitFunc
                    End If
                    
                    ' s1f25を送信待機へ
                    Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                    
                        
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f23 受信失敗
                    Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:Reception failure :" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
                
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s1f24 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f24 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:Sending failed :" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
        
        Case Else
            Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:Unknown step state [" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:Sequence complete [" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pVID = Nothing
    Set pRPTID = Nothing
    Set pCEID = Nothing
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pVidList = Nothing
    Set pCeidList = Nothing
Exit Sub

ErrFunc:
    Call zsubLogEvt("EventControl.zsubSeqCollectionEventListRequest:exception [" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub
' <===
' ---------------------------------------------------------------------------
' 関数名：HostEvent_AlarmDetected
' 機  能：アラーム発生イベント通知
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_AlarmDetected()

    Call SetHostEvent(E_EventCtrlDATAID.AlarmDetected)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_AlarmCleared
' 機  能：アラーム解除イベント通知
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_AlarmCleared()

    Call SetHostEvent(E_EventCtrlDATAID.AlarmCleared)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_EqConstChange
' 機  能：装置定数変更イベント通知
' 引  数：StringListClass   : ECID番号一覧
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_EqConstChange(ByRef pList As StringListClass)
    Dim Lp1         As Long
    Dim lngCount    As Long
    
    If pList Is Nothing Then
        Exit Sub
    End If
        
    ' 更新するECIDがあるか判定する
    lngCount& = pList.Count
    If lngCount& = 0 Then
        ' 更新データなし
        Exit Sub
    End If

    ' 変更したパラメータの数分イベント報告を行う
    For Lp1& = 0 To lngCount& - 1
        Call SetHostEvent(E_EventCtrlDATAID.OperatorEqConstantChg, , , , , CInt(pList.Strings(Lp1&)))
    Next Lp1&
        
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_MessageRecognition
' 機  能：メッセージ確認イベント通知
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_MessageRecognition()

    Call SetHostEvent(E_EventCtrlDATAID.MessageRecognition)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_OperatorCmdIssued
' 機  能：オペレータ操作イベント通知
' 引  数：Integer   : オペレータコマンド
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_OperatorCmdIssued(ByVal intOpCmd As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.OperatorCommandIssued, , , , , , , , , , , intOpCmd)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_EqAuto
' 機  能：装置自動イベント通知
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_EqAuto()

    Call SetHostEvent(E_EventCtrlDATAID.EqStatusAuto)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_EqManual
' 機  能：装置手動イベント通知
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_EqManual()

    Call SetHostEvent(E_EventCtrlDATAID.EqStatusManual)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_EqProcessStatusChange
' 機  能：プロセス状態変更イベント通知
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_PSM(ByVal intPSM As Integer)

    Select Case intPSM%
    Case 1 To 10
        Call SetHostEvent(E_EventCtrlDATAID.PSM01 - 1& + CLng(intPSM))
    End Select

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_RFIDUnuse
' 機  能：RFID Unuseイベント通知
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_RFIDUnuse(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.RFIDUnuse, intPortNum%)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_RFIDUse
' 機  能：RFID Useイベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_RFIDUse(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.RFIDUse, intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_RecipeDelete
' 機  能：レシピ削除イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_RecipeDelete(ByVal strPPID As String)

    Call SetHostEvent(E_EventCtrlDATAID.ProcessProgramChange, 0, 0, 0, strPPID$, , , , 3)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_RecipeCreate
' 機  能：レシピ作成イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_RecipeCreate(ByVal strPPID As String)

    Call SetHostEvent(E_EventCtrlDATAID.ProcessProgramChange, 0, 0, 0, strPPID$, , , , 1)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_RecipeEdit
' 機  能：レシピ編集イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_RecipeEdit(ByVal strPPID As String)
    
    Call SetHostEvent(E_EventCtrlDATAID.ProcessProgramChange, 0, 0, 0, strPPID$, , , , 2)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_SignalLightChange
' 機  能：シグナルタワーライト変化イベント通知
' 引  数：String    : シグナルタワー変化状態
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_SignalLightChange(ByVal strLightStatus As String)

    Call SetHostEvent(E_EventCtrlDATAID.SignalLightChg, , , , , , , strLightStatus)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_LPTSM
' 機  能：Load Port Transfer 状態変化イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_LPTSM(ByVal intLPTSM As Integer, ByVal intPortNum As Integer)

    Select Case intLPTSM%
    Case 1 To 13
        Call SetHostEvent(E_EventCtrlDATAID.LPTSM01 - 1& + CLng(intLPTSM%), intPortNum%)
    End Select
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_LPRSM
' 機  能：ポート予約 イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_LPRSM(ByVal intLPRSM As Integer, ByVal intPortNum As Integer)

    Select Case intLPRSM%
    Case 1 To 3
        Call SetHostEvent(E_EventCtrlDATAID.LPRSM01 - 1& + CLng(intLPRSM), intPortNum%)
    End Select

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_MaterialReceived
' 機  能：キャリア受け取りイベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_MaterialReceived(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.MaterialReceived, intPortNum%)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_MaterialRemoved
' 機  能：キャリア削除イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_MaterialRemoved(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.MaterialRemoved, intPortNum%)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_AMSM
' 機  能：ポートアクセスモードイベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_AMSM(ByVal intAMSM As Integer, ByVal intPortNum As Integer)

    Select Case intAMSM%
    Case 1 To 4
        Call SetHostEvent(E_EventCtrlDATAID.AMSM01 - 1& + CLng(intAMSM), intPortNum%)
    End Select
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_LoadPortClamp
' 機  能：キャリアクランプイベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_LoadPortClamp(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.CarrierClamped, intPortNum%)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_LoadPortUnclamp
' 機  能：キャリアアンクランプイベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_LoadPortUnclamp(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.CarrierUnclamped, intPortNum%)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_CarrierDocked
' 機  能：キャリアドックイベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_CarrierDocked(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.CarrierDocked, intPortNum%)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_CarrierUndocked
' 機  能：キャリアアンドックイベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_CarrierUndocked(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.CarrierUndocked, intPortNum%)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_CarrierLocationChanged_LP
' 機  能：キャリアロードポート位置変更イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_CarrierLocationChanged_LP(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.CarrierLocationChanged, intPortNum%, , , , , , , , 1)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_CarrierLocationChanged_FIMS
' 機  能：キャリアFIMS位置変更イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_CarrierLocationChanged_FIMS(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.CarrierLocationChanged, intPortNum%, , , , , , , , 2)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_SLSM
' 機  能：基板ロケーション変更イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_SLSM(ByVal intSLSM As Integer, ByVal intBatchNum As Integer, _
                          ByVal intSlotNum As Integer, ByVal intSubstType As Integer)

    Select Case intSLSM%
    Case 1 To 2
        Call SetHostEvent(E_EventCtrlDATAID.SLSM01 - 1& + CLng(intSLSM%), , intBatchNum%, intSlotNum%, , , , , , , intSubstType%)
    End Select

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_SOSM
' 機  能：基板オブジェクト変更イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_SOSM(ByVal intSOSM As Integer, ByVal intBatchNum As Integer, _
                          ByVal intSlotNum As Integer, ByVal intSubstType As Integer)

    Select Case intSOSM%
    ' Rep. 2015/10/17 by Y.Tanabe ***>
    'Case 1 To 14
    Case 1 To 21
    ' <***
        Call SetHostEvent(E_EventCtrlDATAID.SOSM01 - 1& + CLng(intSOSM%), , intBatchNum%, intSlotNum%, , , , , , , intSubstType%)
    End Select

End Sub

' Ins. 2015/10/14 by Y.Tanabe ***>
' ---------------------------------------------------------------------------
' 関数名：HostEvent_FrameIDReaderAvailable
' 機  能：FrameIDリーダー有効イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_FrameIDReaderAvailable()

    Call SetHostEvent(E_EventCtrlDATAID.SubstrateIDReaderAvailable1)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_WaferIDReaderAvailable
' 機  能：WaferIDリーダー有効イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_WaferIDReaderAvailable()

    Call SetHostEvent(E_EventCtrlDATAID.SubstrateIDReaderAvailable2)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_QRCodeReaderAvailable
' 機  能：QRCodeリーダー有効イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_QRCodeReaderAvailable()

    Call SetHostEvent(E_EventCtrlDATAID.SubstrateIDReaderAvailable3)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_FrameIDReaderUnavailable
' 機  能：FrameIDリーダー無効イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_FrameIDReaderUnavailable()

    Call SetHostEvent(E_EventCtrlDATAID.SubstrateIDReaderUnavailable1)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_WaferIDReaderUnavailable
' 機  能：WaferIDリーダー無効イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_WaferIDReaderUnavailable()

    Call SetHostEvent(E_EventCtrlDATAID.SubstrateIDReaderUnavailable2)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_QRCodeReaderUnavailable
' 機  能：QRCodeリーダー無効イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_QRCodeReaderUnavailable()

    Call SetHostEvent(E_EventCtrlDATAID.SubstrateIDReaderUnavailable3)

End Sub
' <***

' ---------------------------------------------------------------------------
' 関数名：HostEvent_COSM
' 機  能：キャリアオブジェクト状態変化イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_COSM(ByVal intCOSM As Integer, ByVal intPortNum As Integer)

    Select Case intCOSM%
    Case 1 To 21
        Call SetHostEvent(E_EventCtrlDATAID.COSM01 - 1& + CLng(intCOSM%), intPortNum%)
    End Select
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_CarrierOpened
' 機  能：オープナードアオープン イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_CarrierOpened(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.CarrierOpened, intPortNum%)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_OpenerDoorClose
' 機  能：オープナードアクローズ イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_CarrierClosed(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.CarrierClosed, intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_LPCASM
' 機  能：キャリア関連付けイベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_LPCASM(ByVal intLPCASM As Integer, ByVal intPortNum As Integer)

    Select Case intLPCASM%
    Case 1 To 4
        Call SetHostEvent(E_EventCtrlDATAID.LPCASM01 - 1& + CLng(intLPCASM%), intPortNum%)
    End Select

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_CarrierCancel
' 機  能：キャリアキャンセル イベント通知
' 引  数：Integer   : ポート番号
'       ：Integer   : バッチ番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_CarrierCancel(ByVal intPortNum As Integer, intBatchNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.CarrierCancel, intPortNum%, intBatchNum%)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_LotStart
' 機  能：ロット処理開始 イベント通知
' 引  数：Integer   : バッチ番号
' 戻り値：なし
' ---------------------------------------------------------------------------
' Rep. 2016/03/23 by Y.Tanabe ***>
'Public Sub HostEvent_LotStart(ByVal intPortNum As Integer, ByVal intBatchNum As Integer)
'
'    Call SetHostEvent(E_EventCtrlDATAID.LotProcessStart, intPortNum%, intBatchNum%)
'
'End Sub
Public Sub HostEvent_LotStart(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal strPRJobID As String)

    Call SetHostEvent(E_EventCtrlDATAID.LotProcessStart, intPortNum%, intBatchNum%, , , , , , , , , , , , strPRJobID$)

End Sub
' <***

' ---------------------------------------------------------------------------
' 関数名：HostEvent_LotProcessCompleteData
' 機  能：ロット処理終了データ報告 イベント通知
' ---------------------------------------------------------------------------
' Rep. 2016/03/22 by Y.Tanabe ***>
'Public Sub HostEvent_LotProcessCompeteData(ByVal intPortNum As Integer, ByVal intBatchNum As Integer)
'
'    Call SetHostEvent(E_EventCtrlDATAID.LotProcessCompleteData, intPortNum%, intBatchNum%)
'
'End Sub

Public Sub HostEvent_LotProcessCompeteData(ByVal intPortNum As Integer, _
                                           ByVal intBatchNum As Integer, _
                                           ByVal strPRJobID As String)

    Call SetHostEvent(E_EventCtrlDATAID.LotProcessCompleteData, intPortNum%, intBatchNum%, , , , , , , , , , , , strPRJobID$)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_LotProcessComplete
' 機  能：ロット処理終了 イベント通知
' ---------------------------------------------------------------------------
'Public Sub HostEvent_LotProcessCompete(ByVal intPortNum As Integer, ByVal intBatchNum As Integer)
'
'    Call SetHostEvent(E_EventCtrlDATAID.LotProcessComplete, intPortNum%, intBatchNum%)
'
'End Sub
Public Sub HostEvent_LotProcessCompete(ByVal intPortNum As Integer, _
                                       ByVal intBatchNum As Integer, _
                                       ByVal strPRJobID As String)

    Call SetHostEvent(E_EventCtrlDATAID.LotProcessComplete, intPortNum%, intBatchNum%, , , , , , , , , , , , strPRJobID$)
    
End Sub
' <***

' ---------------------------------------------------------------------------
' 関数名：HostEvent_WaferProcessStart
' 機  能：ウェハ処理開始 イベント通知
' ---------------------------------------------------------------------------
' Rep. 2016/03/23 by Y.Tanabe ***>
'Public Sub HostEvent_WaferProcessStart(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal intSlotNum As Integer)
'
'    Call SetHostEvent(E_EventCtrlDATAID.WaferProStart, intPortNum%, intBatchNum%, intSlotNum%)
'
'End Sub
Public Sub HostEvent_WaferProcessStart(ByVal intPortNum As Integer, _
                                       ByVal intBatchNum As Integer, _
                                       ByVal intSlotNum As Integer, _
                                       ByVal strPRJobID As String)

    Call SetHostEvent(E_EventCtrlDATAID.WaferProStart, intPortNum%, intBatchNum%, intSlotNum%, , , , , , , , , , , strPRJobID$)

End Sub
' <***

' ---------------------------------------------------------------------------
' 関数名：HostEvent_WaferProcessCompleteData
' 機  能：ウェハ処理完了データ報告 イベント通知
' ---------------------------------------------------------------------------
' Rep. 2016/03/23 by Y.Tanabe ***>
'Public Sub HostEvent_WaferProcessCompleteData(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal intSlotNum As Integer)
'
'    Call SetHostEvent(E_EventCtrlDATAID.WaferProCompleteData, intPortNum%, intBatchNum%, intSlotNum%)
'
'End Sub
Public Sub HostEvent_WaferProcessCompleteData(ByVal intPortNum As Integer, _
                                              ByVal intBatchNum As Integer, _
                                              ByVal intSlotNum As Integer, _
                                              ByVal strPRJobID As String)

    Call SetHostEvent(E_EventCtrlDATAID.WaferProCompleteData, intPortNum%, intBatchNum%, intSlotNum%, , , , , , , , , , , strPRJobID$)

End Sub
' <***

' ---------------------------------------------------------------------------
' 関数名：HostEvent_WaferProcessComplete
' 機  能：ウェハ処理完了 イベント通知
' ---------------------------------------------------------------------------
' Rep. 2015/03/23 by Y.Tanabe ***>
'Public Sub HostEvent_WaferProcessComplete(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal intSlotNum As Integer)
'
'    Call SetHostEvent(E_EventCtrlDATAID.WaferProComplete, intPortNum%, intBatchNum%, intSlotNum%)
'
'End Sub
Public Sub HostEvent_WaferProcessComplete(ByVal intPortNum As Integer, _
                                          ByVal intBatchNum As Integer, _
                                          ByVal intSlotNum As Integer, _
                                          ByVal strPRJobID As String)
    
    Call SetHostEvent(E_EventCtrlDATAID.WaferProComplete, intPortNum%, intBatchNum%, intSlotNum%, , , , , , , , , , , strPRJobID$)
    
End Sub
' <***

' ---------------------------------------------------------------------------
' 関数名：HostEvent_GlassProcessCompleteData
' 機  能：ガラス処理完了データ報告 イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_GlassProcessCompleteData(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal intSlotNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.GlassProCompleteData, intPortNum%, intBatchNum%, intSlotNum%)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_GlassProcessComplete
' 機  能：ガラス処理完了 イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_GlassProcessComplete(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal intSlotNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.GlassProComplete, intPortNum%, intBatchNum%, intSlotNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_CarrierIDReadFail
' 機  能：QRコード読込エラー イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_CarrierIDReadFail(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.CarrierIDReadFail, intPortNum%)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_WaferUnsettled
' 機  能：ウェハ未処理 イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_WaferUnsettled(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal intSlotNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.WaferUnsettled, intPortNum%, intBatchNum%, intSlotNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_QRReadError
' 機  能：QRコード読込エラー イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_QRReadError(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal intSlotNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.QRReadErr, intPortNum%, intBatchNum%, intSlotNum%, , , CInt(E_StageKind.TransferRobot))

End Sub

' Ins. 2015/11/04 by Y.Tanabe ***>
' ---------------------------------------------------------------------------
' 関数名：HostEvent_WaferAlignmentError
' 機  能：ウエハアライメント異常 イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_WaferAlignmentError(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal intSlotNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.WaferAignmentErr, intPortNum%, intBatchNum%, intSlotNum%, , , CInt(E_StageKind.Alignment))

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_PeelStartPosDetectError
' 機  能：ピール開始位置検知異常 イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_PeelStartPosDetectError(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal intSlotNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.PeelStartPosDetectErr, intPortNum%, intBatchNum%, intSlotNum%, , , CInt(E_StageKind.TurnTablePeel))

End Sub

'akliu20240823 insert new event
Public Sub HostEvent_PeelImgResult(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal intSlotNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.PeelCCDResult, intPortNum%, intBatchNum%, intSlotNum%, , , CInt(E_StageKind.TurnTablePeel))

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_WaferIDError
' 機  能：WaferID読込エラー イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_WaferIDError(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal intSlotNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.WaferIDReadErr, intPortNum%, intBatchNum%, intSlotNum%, , , CInt(E_StageKind.Alignment))

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_FrameIDError
' 機  能：FrameID読込エラー イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_FrameIDError(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal intSlotNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.FrameIDReadErr, intPortNum%, intBatchNum%, intSlotNum%, , , CInt(E_StageKind.Alignment))

End Sub
' <***

' ---------------------------------------------------------------------------
' 関数名：HostEvent_NotchDetectError
' 機  能：ノッチ検出エラー イベント通知
' ---------------------------------------------------------------------------
Public Sub HostEvent_NotchDetectError(ByVal intPortNum As Integer, ByVal intBatchNum As Integer, ByVal intSlotNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.NotchDetectErr, intPortNum%, intBatchNum%, intSlotNum%, , , E_StageKind.Alignment)

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_PJSM
' 機  能：Process Job 状態変化イベント通知
' 引  数：String        : PRJobID
'       ：E_PJ_State    : PJState
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_PJSM(ByVal intPJSM As Integer, ByVal strPRJobID As String, ByVal ePJState As E_PJ_State)

    Select Case intPJSM%
    Case 1 To 18
        Call SetHostEvent(E_EventCtrlDATAID.PJSM01 - 1& + CLng(intPJSM%), , , , , , , , , , , , , , strPRJobID$, ePJState)
    End Select

End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_CJSM
' 機  能：Control Job 状態変化イベント通知
' 引  数：String        : CtrlJobID
'       ：E_CJ_State    : CJState
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_CJSM(ByVal intCJSM As Integer, ByVal strCtrlJobID As String, ByVal eCJState As E_CJ_State)

    Select Case intCJSM%
    Case 1 To 13
        Call SetHostEvent(E_EventCtrlDATAID.CJSM01 - 1& + CLng(intCJSM%), , , , , , , , , , , , strCtrlJobID$, eCJState)
    End Select

End Sub

' Del. 2015/03/13 by Y.Tanabe ***>
'' ---------------------------------------------------------------------------
'' 関数名：HostEvent_E84TimeoutRelated
'' 機  能：E84タイムアウト関連イベント通知
'' 引  数：Integer   : ポート番号
'' 戻り値：なし
'' ---------------------------------------------------------------------------
'Public Sub HostEvent_E84TimeoutRelated(ByVal intPortNum As Integer)
'
'    Call SetHostEvent(E_EventCtrlDATAID.E84TimeoutRelated, intPortNum%)
'
'End Sub
'
'' ---------------------------------------------------------------------------
'' 関数名：HostEvent_AccessModeViolation
'' 機  能：アクセスモード違反イベント通知
'' 引  数：Integer   : ポート番号
'' 戻り値：なし
'' ---------------------------------------------------------------------------
'Public Sub HostEvent_AccessModeViolation(ByVal intPortNum As Integer)
'
'    Call SetHostEvent(E_EventCtrlDATAID.AccessModeViolation, intPortNum%)
'
'End Sub
' <***

' Ins. 2015/10/20 by Y.Tanabe ***>
' ---------------------------------------------------------------------------
' 関数名：HostEvent_AccessModeViolation_AlarmCleared
' 機  能：アクセスモード違反解除イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_AccessModeViolation_AlarmCleared(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_AVLD_AlarmCleared + CLng(intPortNum% - 1), intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_AccessModeViolation_AlarmSet
' 機  能：アクセスモード違反イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_AccessModeViolation_AlarmSet(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_AVLD_AlarmSet + CLng(intPortNum% - 1), intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_AccessModeViolation_ULD_AlarmCleared
' 機  能：アクセスモード違反解除イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_AccessModeViolation_ULD_AlarmCleared(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_AVUL_AlarmCleared + CLng(intPortNum% - 1), intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_AccessModeViolation_ULD_AlarmSet
' 機  能：アクセスモード違反イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_AccessModeViolation_ULD_AlarmSet(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_AVUL_AlarmSet + CLng(intPortNum% - 1), intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_TP1_AlarmCleared
' 機  能：TP1アラーム解除イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_TP1_AlarmCleared(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_TP1_AlarmCleared + CLng(intPortNum% - 1), intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_TP1_AlarmSet
' 機  能：TP1アラーム発生イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_TP1_AlarmSet(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_TP1_AlarmSet + CLng(intPortNum% - 1), intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_TP2_AlarmCleared
' 機  能：TP2アラーム解除イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_TP2_AlarmCleared(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_TP2_AlarmCleared + CLng(intPortNum% - 1), intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_TP2_AlarmSet
' 機  能：TP2アラーム発生イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_TP2_AlarmSet(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_TP2_AlarmSet + CLng(intPortNum% - 1), intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_TP3_AlarmCleared
' 機  能：TP3アラーム解除イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_TP3_AlarmCleared(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_TP3_AlarmCleared + CLng(intPortNum% - 1), intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_TP3_AlarmSet
' 機  能：TP3アラーム発生イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_TP3_AlarmSet(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_TP3_AlarmSet + CLng(intPortNum% - 1), intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_TP4_AlarmCleared
' 機  能：TP4アラーム解除イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_TP4_AlarmCleared(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_TP4_AlarmCleared + CLng(intPortNum% - 1), intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_TP4_AlarmSet
' 機  能：TP4アラーム発生イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_TP4_AlarmSet(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_TP4_AlarmSet + CLng(intPortNum% - 1), intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_TP5_AlarmCleared
' 機  能：TP5アラーム解除イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_TP5_AlarmCleared(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_TP5_AlarmCleared + CLng(intPortNum% - 1), intPortNum%)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：HostEvent_TP5_AlarmSet
' 機  能：TP5アラーム発生イベント通知
' 引  数：Integer   : ポート番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub HostEvent_TP5_AlarmSet(ByVal intPortNum As Integer)

    Call SetHostEvent(E_EventCtrlDATAID.LP1_TP5_AlarmSet + CLng(intPortNum% - 1), intPortNum%)
    
End Sub
' <***

' ---------------------------------------------------------------------------
' 関数名：Set_HostEvent
' 機  能：イベント通知
' 引  数：E_EventCtrlDATAID : イベントデータID
'       ：Integer           : ポート番号
'       ：Integer           : バッチ番号
'       ：Integer           : スロット番号
'       ：String            : PPID
'       ：Integer           : ECID番号
'       ：Integer           : ステージ番号
'       ：String            : シグナルライト点灯状態
'       ：Integer           : レシピ変更状態(1:作成, 2:編集, 3:削除)
'       ：Integer           : キャリア停止位置(1:Load Port位置, 2:FIMS位置)
'       ：Integer           : オペレータコマンド
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub SetHostEvent(ByVal eDataID As E_EventCtrlDATAID, Optional ByVal intPortNum As Integer = 0, _
                                                             Optional ByVal intBatchNum As Integer = 0, _
                                                             Optional ByVal intSlotNum As Integer = 0, _
                                                             Optional ByVal strPPID As String = "", _
                                                             Optional ByVal intEcidNum As Integer = 0, _
                                                             Optional ByVal intStageNum As Integer = -1, _
                                                             Optional ByVal strSignalLight As String = "", _
                                                             Optional ByVal intPPChgStatus As Integer = 2, _
                                                             Optional ByVal intCarrierPos As Integer = 0, _
                                                             Optional ByVal intSubstrate As Integer = -1, _
                                                             Optional ByVal intOperatorCmd As Integer = -1, _
                                                             Optional ByVal strCtrlJobID As String = "", _
                                                             Optional ByVal eCJState As E_CJ_State = E_CJ_State.NoState, _
                                                             Optional ByVal strPRJobID As String = "", _
                                                             Optional ByVal ePJState As E_PJ_State = E_PJ_State.NoState)

    Dim Lp1                 As Long
    Dim lngCount            As Long
    Dim lngVid              As Long
    Dim lngAns              As Long
    Dim strData             As String
    Dim pList               As StringListClass
    
    Set pList = New StringListClass
    
    ' データIDに関連付けられたVID番号の一覧を取得する
    Call Get_VIDList(eDataID, pList)
    
    lngCount& = pList.Count
    
    For Lp1& = 0 To lngCount& - 1
    
        lngVid& = CLng(pList.Strings(Lp1&))
        
        ' Rep. 2015/11/13 by Y.Tanabe ***>
        '' SVIDは既に変数にセットされているので、DVIDの値のみ取得する
        'If lngVID& >= E_DvidList.EquipmentConstant Then
        If lngVid& >= E_EcidList.CommTimeout Then
            ' ECIDの値を設定する
            Call Set_ECIDValue(lngVid&)
            
        ElseIf lngVid& >= E_DvidList.EquipmentConstant Then
        ' <***
            ' DVIDの値を設定する
            Call Set_DVIDValue(eDataID, lngVid&, intPortNum%, intBatchNum%, intSlotNum%, _
                               strPPID$, intEcidNum%, intStageNum%, strSignalLight$, intPPChgStatus%, _
                               intCarrierPos%, intSubstrate, intOperatorCmd, _
                               strCtrlJobID, eCJState, strPRJobID, ePJState)
        End If
    
    Next Lp1&
    
    Set pList = Nothing

    ' イベントを生成する
    lngAns& = CreateEventReport(eDataID)
        
    If lngAns& < 0 Then
        strData$ = ": DataID=" & CStr(eDataID) & ", IndexNo.=" & CStr(intPortNum) & ", SlotNo.=" & CStr(intSlotNum) & _
                    ", PPID=" & strPPID$ & ", ECID=" & CStr(intEcidNum%) & ", StageNo.=" & CStr(intStageNum%) & _
                    ", SignalLight=" & strSignalLight$ & ", PPChgStatus=" & CStr(intPPChgStatus%) & _
                    ", intCarrierPos=" & CStr(intCarrierPos%)
        Call zsubLog("SetHostEvent", strData$, True)
    End If
        
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLog
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：String  : ﾛｸﾞ文字列(詳細)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' status：新規作成
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
                    Optional ByVal strDesc As String = "", _
                    Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
        strFail$ = ": ProcessFail "

    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("EventControl." & strLog$, blnErr)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：GetDVIDUnitCount
' 機  能：Unitの配列数を取得する
' 引  数：E_DvidList : DVID
' 戻り値：Unitの配列数
' ---------------------------------------------------------------------------
Private Function GetDVIDUnitCount(ByVal e_DVID As E_DvidList) As Long
    Dim pUnit   As ItemUnit

    If e_DVID <> 4024 Then ' allen 20190826 bug
        Set pUnit = Me.ListVID.UnitByDVID(CStr(e_DVID)).Unit
    
        If pUnit Is Nothing Then
            GetDVIDUnitCount& = 0
        Else
            GetDVIDUnitCount& = pUnit.Count
        End If
    
        Set pUnit = Nothing
    End If  ' allen 20190826 bug

End Function

' ---------------------------------------------------------------------------
' 関数名：GetDVIDUnitSize
' 機  能：Unitの文字数を取得する
' 引  数：E_DvidList : DVID
' 戻り値：Unitのサイズ
' ---------------------------------------------------------------------------
Private Function GetDVIDUnitSize(ByVal e_DVID As E_DvidList) As Long
    Dim pUnit   As ItemUnit
    On Error GoTo err1
    Set pUnit = Me.ListVID.UnitByDVID(CStr(e_DVID)).Unit
    
    If pUnit Is Nothing Then
        GetDVIDUnitSize& = 0
    Else
        GetDVIDUnitSize& = pUnit.length
    End If
err1:
    Set pUnit = Nothing
    
End Function

' ---------------------------------------------------------------------------
' 関数名：GetDVIDUnitListClass
' 機  能：List構造の2階層目のアイテム数を取得する
' 引  数：E_DvidList : DVID
' 戻り値：2階層目のアイテム数
' ---------------------------------------------------------------------------
Private Function GetDVIDListClass(ByVal e_DVID As E_DvidList) As Long
    Dim pVidUnit   As VidUnit
    
    Set pVidUnit = Me.ListVID.UnitByDVID(CStr(e_DVID))
    
    If pVidUnit Is Nothing Then
        GetDVIDListClass& = 0
    Else
        GetDVIDListClass& = pVidUnit.lngList
    End If
    
    Set pVidUnit = Nothing
    
End Function

' ---------------------------------------------------------------------------
' 関数名：Get_VIDList
' 機  能：' DataIDにリンクされたDVID番号の一覧を取得する
' 引  数：E_EventCtrlDATAID : DataID
'       ：StringListClass   : DVID番号の一覧
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub Get_VIDList(ByVal e_DataID As E_EventCtrlDATAID, ByRef pList As StringListClass)
    Dim Lp1                 As Long
    Dim Lp2                 As Long
    Dim Lp3                 As Long
    Dim lngCEIDCount        As Long
    Dim lngRPTIDCount       As Long
    Dim lngVIDCount         As Long
    Dim lngItem             As Long
    Dim strVIDName          As String
    Dim pRPTID              As RptidUnit
    Dim pCEID               As CeidUnit
    Dim pDATAID             As DataidUnit
    
    Call pList.Clear
    
    Set pDATAID = Me.ListDATAID.UnitByDataid(e_DataID)
    
    If pDATAID Is Nothing Then
        Call g_clsSemiControl.LogPrint("EventControl.Get_VIDList: Can not refer to DATAID detection [DATAID =" & CStr(e_DataID) & "]", True)
        Exit Sub
    End If
    
    lngCEIDCount = pDATAID.CeidCount
    
    For Lp1& = 0 To lngCEIDCount - 1
        Set pCEID = Me.ListCEID.UnitByCeid(pDATAID.CeidName(Lp1&))
        
        If pCEID Is Nothing Then
            Call g_clsSemiControl.LogPrint("EventControl.Get_VIDList: Can not refer CEID detection [CEID =" & pDATAID.CeidName(Lp1&) & "]", True)
            Exit For
        End If
    
        lngRPTIDCount = pCEID.RptidCount
        
        For Lp2& = 0 To lngRPTIDCount - 1
            Set pRPTID = Me.ListRPTID.UnitByRptid(pCEID.RptidName(Lp2&))
            
            If pRPTID Is Nothing Then
                Call g_clsSemiControl.LogPrint("EventControl.Get_VIDList: Can not refer to RPTID detection [RPTID =" & pCEID.RptidName(Lp2&) & "]", True)
                Exit For
            End If
            
            lngVIDCount = pRPTID.VidCount
            
            For Lp3& = 0 To lngVIDCount - 1
                ' まだリストに同じ番号がなければ、DVID番号をリストに追加する
                strVIDName$ = pRPTID.VidName(Lp3&)
                lngItem = pList.SearchStrings(strVIDName$)
                If lngItem < 0 Then
                    Call pList.Add(strVIDName$)
                End If
                
            Next Lp3&
            
            Set pRPTID = Nothing
            
        Next Lp2&
        
        Set pCEID = Nothing
        
    Next Lp1&

    Set pDATAID = Nothing

End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：DVID
' 引   数：E_DvidList : DVID
'          Long       : ｲﾝﾃﾞｯｸｽ (拡張予約、現在は0のみ有効)
' 入   力：DVIDが示す変数の値
' ===========================================================================
Public Property Let DVID(ByVal enmDvid As E_DvidList, _
                         Optional ByVal lngIndex As Long = 0, _
                         Optional ByVal lngSize As Long = 0, _
                         ByVal vntVal As Variant)
    Dim pUnit   As ItemUnit

    Set pUnit = Me.ListVID.UnitByDVID(CStr(CLng(enmDvid))).Unit
    If Not (pUnit Is Nothing) Then
        If lngSize& > 0 Then
            If lngSize& <> pUnit.Count Then
                Call pUnit.Resize(lngSize)
            End If
        End If
        With pUnit
            If .IsString Then
                .Value(lngIndex) = CStr(vntVal)
            ElseIf .IsNumeric Then
                If IsEmpty(vntVal) Then
                    .Value(lngIndex) = Empty
                Else
                    .Value(lngIndex) = CLng(vntVal)
                End If
            ElseIf .IsFloat Then
                .Value(lngIndex) = CDbl(vntVal)
            End If
        End With
    End If
    Set pUnit = Nothing

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Resize_DVID
' 引   数：E_SvidList : DVID
'          Long       : 変更するサイズ
' ===========================================================================
Public Sub Resize_DVID(ByVal enmDvid As E_DvidList, ByVal lngSize As Long)

    Dim pUnit   As ItemUnit
    
    Call Err.Clear
    On Error Resume Next
    
    Set pUnit = Me.ListVID.UnitByDVID(Trim(CStr(CLng(enmDvid)))).Unit
    
    If lngSize <= 0& Then
        pUnit.LengthZero = True
    
    Else
        pUnit.LengthZero = False
        Call pUnit.Resize(lngSize&)
    End If
    
    Set pUnit = Nothing
    
    On Error GoTo 0
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：Get_DVIDValue
' 機  能：DVIDの値を取得する
' 引  数：E_DvidList    : DVID
'       ：Integer       : ポート番号
'       ：Integer       : バッチ番号
'       ：Integer       : スロット番号
'       ：String        : PPID
'       ：Integer       : ECID番号
'       ：String        : WaferID
'       ：Integer       : ステージ番号
'       ：String        : シグナルライト点灯状態
'       ：Integer       : レシピ変更状態(1:作成, 2:編集, 3:削除)
'       ：Integer       : キャリア停止位置(1:Load Port位置, 2:FIMS位置)
'       ：Integer       : 基板情報 0:Wafer&Galss, 1:Wafer, 2:Glass
'       ：Integer       : オペレータコマンド
'       ：String        : CtrlJobID
'       ：E_CJ_State    : CJState
'       ：String        : PRJobID
'       ：E_PJ_State    : PJState
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub Set_DVIDValue(ByVal eDataID As E_EventCtrlDATAID, _
                          ByVal eDVID As E_DvidList, _
                          ByVal intPortNum As Integer, _
                          ByVal intBatchNum As Integer, _
                          ByVal intSlotNum As Integer, _
                          ByVal strPPID As String, _
                          ByVal intEcidNum As Integer, _
                          ByVal intStageNum As Integer, _
                          ByVal strSignalLight As String, _
                          ByVal intPPChgStatus As Integer, _
                          ByVal intCarrierPos As Integer, _
                          ByVal intSubstrate As Integer, _
                          ByVal intOperatorCmd As Integer, _
                          ByVal strCtrlJobID As String, _
                          ByVal eCJState As E_CJ_State, _
                          ByVal strPRJobID As String, _
                          ByVal ePJState As E_PJ_State)
                            
    Dim intWork         As Integer
    Dim intMax          As Integer
    Dim intNum          As Integer
    Dim Lp2             As Integer
    Dim strWork         As String
    Dim strWork2()      As String
    Dim strWork3()      As String
    Dim Lp1             As Long
    Dim lngUnitSize     As Long
    Dim lngUnitCount    As Long
    Dim lngListClass    As Long
    Dim lngCount2       As Long
    Dim lngCount3       As Long
    Dim lngIndex        As Long
    Dim pList           As StringListClass
    Dim pWork           As StringListClass
                                                        
    intWork% = 0
    strWork$ = ""
    
    ' DVIDの文??を取得する
    lngUnitSize& = GetDVIDUnitSize(eDVID)
                              
    Select Case eDVID

            ' ?置定?
        Case E_DvidList.EquipmentConstant
            DVID(eDVID) = intEcidNum%
        
            ' ア?ー?ID
        Case E_DvidList.AlarmID
            DVID(eDVID) = g_clsAlarmCtrl.AlarmID
        
            ' オペ?ータコマ?ド
        Case E_DvidList.OperatorCommand
            DVID(eDVID) = intOperatorCmd%
       
            ' ?置動作?ード(8Inch/12Inch)
        Case E_DvidList.EquipmentMode

            If g_intWaferMode% = 1 Then

                ' Rep. 2015/10/08 by Y.Tanabe ***>
                'intWork% = 8        ' 8イ?チ?ード
                If g_typSystemParam.typRecipe.intRecipeTypeCount = 1 Then
                    intWork% = 12       ' 12イ?チ?ード
                Else
                    intWork% = 8        ' 8イ?チ?ード
                End If

                ' <***
            Else
                intWork% = 12       ' 12イ?チ?ード
            End If

            DVID(eDVID) = intWork%
        
            ' オペ?ータによって変更された?シピ名
        Case E_DvidList.PPChangeName
            DVID(eDVID) = Trim$(strPPID$)
        
            ' プ?セスプ?グ??の変更内容
        Case E_DvidList.PPChangeStatus
            DVID(eDVID) = intPPChgStatus%
        
            ' シグナ?タ?ー赤色
        Case E_DvidList.SignalLightRedStatus
            DVID(eDVID) = Empty

            If Len(strSignalLight$) >= E_SignalColor.LightRed Then
                strWork$ = Mid(strSignalLight$, E_SignalColor.LightRed, 1)
                DVID(eDVID) = CInt(strWork$)
            End If
        
            ' シグナ?タ?ー黄色
        Case E_DvidList.SignalLightYellowStatus
            DVID(eDVID) = Empty

            If Len(strSignalLight$) >= E_SignalColor.LightYellow Then
                strWork$ = Mid(strSignalLight$, E_SignalColor.LightYellow, 1)
                DVID(eDVID) = CInt(strWork$)
            End If
        
            ' シグナ?タ?ー緑色
        Case E_DvidList.SignalLightGreenStatus
            DVID(eDVID) = Empty

            If Len(strSignalLight$) >= E_SignalColor.LightGreen Then
                strWork$ = Mid(strSignalLight$, E_SignalColor.LightGreen, 1)
                DVID(eDVID) = CInt(strWork$)
            End If
        
            ' シグナ?タ?ー青色
        Case E_DvidList.SignalLightBlueStatus
            DVID(eDVID) = Empty

            If Len(strSignalLight$) >= E_SignalColor.LightBlue Then
                strWork$ = Mid(strSignalLight$, E_SignalColor.LightBlue, 1)
                DVID(eDVID) = CInt(strWork$)
            End If
        
            ' ?ードポートのキ??アID
        Case E_DvidList.CarrierID
            DVID(eDVID) = Empty

            If intPortNum% > 0 Then
                DVID(eDVID) = Trim$(Get_PortCarrierID(intPortNum%))
            End If
        
            ' ?ードポートのポートID
        Case E_DvidList.PortID
            DVID(eDVID) = Empty

            If intPortNum% > 0 Then
                intMax% = g_typSystemParam.typWaferMax.intPortCount%

                For Lp2% = 1 To intMax
                    intNum% = g_typSystemParam.typLoadPort(Lp2%).intHostPortID%

                    If intPortNum% = intNum% Then
                        intWork = g_typSystemParam.typLoadPort(Lp2%).intPortNum%
                        Exit For
                    End If

                Next Lp2%

                If intWork% > 0 Then
                    DVID(eDVID) = intWork%
                End If
            End If
        
            ' ?ケーシ??ID
        Case E_DvidList.LocationID
            DVID(eDVID) = Empty

            If intPortNum% > 0 Then
                DVID(eDVID) = Trim$(Get_CarrierLocationID(intPortNum%))
            End If
        
            ' RFID Mode
        Case E_DvidList.RFIDMode
            DVID(eDVID) = Empty

            If intPortNum% > 0 Then
                DVID(eDVID) = Get_RFIDState(intPortNum%)
            End If
        
            ' Access Mode
        Case E_DvidList.AccessMode
            DVID(eDVID) = Empty

            If intPortNum% > 0 Then
                DVID(eDVID) = Get_AccessModeState(intPortNum%)
            End If
        
            ' ポート搬?状態
        Case E_DvidList.PortTransferState
            DVID(eDVID) = Empty

            If intPortNum% > 0 Then
                DVID(eDVID) = Get_PortTransferState(intPortNum%)
            End If
    
            ' ポート関連付け状態
        Case E_DvidList.PortAssociationState
            DVID(eDVID) = Empty

            If intPortNum% > 0 Then
                DVID(eDVID) = Get_CarrierAssociationState(intPortNum%)
            End If
        
            ' ポート予約状態
        Case E_DvidList.LoadPortReservationState
            DVID(eDVID) = Empty

            If intPortNum% > 0 Then
                DVID(eDVID) = Get_PortReserveState(intPortNum%)
            End If
        
            ' キ??アク??プ状態
        Case E_DvidList.CarrierClampStatus
            DVID(eDVID) = Empty

            If intPortNum% > 0 Then
                DVID(eDVID) = Get_CarrierClampState(intPortNum%)
            End If
    
            ' キ??アオープ?状態
        Case E_DvidList.CarrierOpenStatus
            DVID(eDVID) = Empty

            If intPortNum% > 0 Then
                DVID(eDVID) = Get_OpenerDoorState(intPortNum%)
            End If
        
            ' キ??アドック状態
        Case E_DvidList.CarrierDockStatus

            If intPortNum% > 0 Then
                DVID(eDVID) = Get_CarrierDockStatus(intPortNum%)
            End If
        
            ' キ??アアクセス状態
        Case E_DvidList.CarrierAccessingStatus
            DVID(eDVID) = Empty

            If intPortNum% > 0 Then
                DVID(eDVID) = Get_CarrierAccessState(intPortNum%)
            End If
        
            ' キ??アIDステータス
        Case E_DvidList.CarrierIDStatus
            DVID(eDVID) = Empty

            If intPortNum% > 0 Then
                DVID(eDVID) = Get_CarrierIDStatus(intPortNum%)
            End If
        
            ' ス?ットマップステータス
        Case E_DvidList.SlotMapStatus
            DVID(eDVID) = Empty

            If intPortNum% > 0 Then
                DVID(eDVID) = Get_SlotMapState(intPortNum%)
            End If
    
            ' ス?ットマップ
        Case E_DvidList.SlotMap
            lngUnitCount& = GetDVIDUnitCount(eDVID)

            If intPortNum% > 0 Then

                For Lp1& = 1 To lngUnitCount&
                    DVID(eDVID, Lp1& - 1&) = Get_CarrierSlotMap(intPortNum%, Lp1&)
                Next Lp1&

            End If
        
            ' SlotMapNotReadからWaitingFotHostへ移行した?由
        Case E_DvidList.Reason
            DVID(eDVID) = Empty

            If eDataID = E_EventCtrlDATAID.COSM14 Then
                If intPortNum% > 0 Then
                    DVID(eDVID) = Get_SlotMapReason(intPortNum%)
                Else
                    DVID(eDVID) = Empty
                End If
            End If
        
            ' コ?ト?ー?ジ?ブID
        Case E_DvidList.CtrlJobID
            DVID(eDVID) = strCtrlJobID$
    
            ' コ?ト?ー?ジ?ブ状態
        Case E_DvidList.State
            DVID(eDVID) = eCJState
    
            ' プ?セスジ?ブID
        Case E_DvidList.PRJobID
            DVID(eDVID) = strPRJobID$
        
            ' プ?セスジ?ブ状態
        Case E_DvidList.PRJobState
            DVID(eDVID) = ePJState
                
            ' Table ID
        Case E_DvidList.TableId
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                strWork$ = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strTableID$)

                If DegitCheck(strWork$) Then
                    DVID(eDVID) = CInt(strWork$)
                End If
            End If
        
            ' PPID
        Case E_DvidList.PPID
            DVID(eDVID) = Empty

            If (intBatchNum% > 0) And (intSlotNum% > 0) Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strRecipeID$)
            End If

            ' WaferID
        Case E_DvidList.WaferID
            DVID(eDVID) = Empty

            If (intBatchNum% > 0) And (intSlotNum% > 0) Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strWaferID$)
            End If
        
            ' GlassID
        Case E_DvidList.GlassID
            DVID(eDVID) = Empty

            If (intBatchNum% > 0) And (intSlotNum% > 0) Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strGlassID$)
            End If
        
            ' FrameID
        Case E_DvidList.FrameID
            DVID(eDVID) = Empty

            If (intBatchNum% > 0) And (intSlotNum% > 0) Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strFrameID$)
            End If
        
            ' 搬入ポートのキ??アID
        Case E_DvidList.LoadingCarrierID
            DVID(eDVID) = Empty

            If intBatchNum% > 0 Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).strLoadingCarrierID$)
            End If
        
            ' 搬出ポートのキ??アID
        Case E_DvidList.UnloadingCarrierID
            DVID(eDVID) = Empty

            If intBatchNum% > 0 Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).strUnloadingCarrierID$)
            End If

            ' ガ?ス搬出ポートのキ??アID
        Case E_DvidList.GlassUnloadingCarrierID
            DVID(eDVID) = Empty

            If intBatchNum% > 0 Then
                ' DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).strGlassULDCarrierID$)  20260410 Chester
                  DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strGlassUnloadCarrierID)
            End If
    
            ' 搬入ポートのポートID
        Case E_DvidList.LoadingPortID
            DVID(eDVID) = Empty

            If intBatchNum% > 0 Then
                DVID(eDVID) = g_typBatData(intBatchNum%).intLPNum%
            End If
        
            ' 搬出ポートのポートID
        Case E_DvidList.UnloadingPortID
            DVID(eDVID) = Empty

            If intBatchNum% > 0 Then
                DVID(eDVID) = g_typBatData(intBatchNum%).intUPNum%
            End If
        
            ' ガ?ス搬出ポートのポートID
        Case E_DvidList.GlassUnloadingPortID
            DVID(eDVID) = Empty

            If intBatchNum% > 0 Then
                DVID(eDVID) = g_typBatData(intBatchNum%).intGUPNum%
            End If
    
            ' ?ット??開始?間
        Case E_DvidList.LotStartTime
            DVID(eDVID) = Empty

            If intBatchNum% > 0 Then
                DVID(eDVID) = Trim(g_typBatData(intBatchNum%).strStartDate$)
            End If

            ' ?ット??完了?間
        Case E_DvidList.LotCompleteTime
            DVID(eDVID) = Empty

            If intBatchNum% > 0 Then
                DVID(eDVID) = Trim(g_typBatData(intBatchNum%).strEndDate$)
            End If
        
            ' ウェハ??開始?間
        Case E_DvidList.WaferStartTime
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = Trim(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strStartDate$)
            End If
        
            ' ウェハ??完了?間
        Case E_DvidList.WaferCompleteTime
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = Trim(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strEndDate$)
            End If
        
            ' ウェハ取り出しス?ット番?
        Case E_DvidList.LoadingSlot
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).intLoadSlotNum%
            End If

            ' ウェハを収納したス?ット番?
        Case E_DvidList.UnloadingSlot
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).intUnloadSlotNum%
            End If
        
            ' ガ?スを収納したス?ット番?
        Case E_DvidList.GlassUnloadingSlot
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).intGlassULDSlotNum%
            End If
        
            ' ウェハ??完了?の状態
        Case E_DvidList.WaferCompleteStatus
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strWaferEndData$)
            End If
        
            ' QR Code
        Case E_DvidList.QRcode
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strQRCode$)
            End If
        
            ' ?ーザー現在値
        Case E_DvidList.LaserCurrentValue
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strLaserCurrent$)
            End If
        
            ' ?ーザースピード
        Case E_DvidList.LaserSpeedValue
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strLaserSpeed$)
            End If
        
            ' ?ーザー照射?間
        Case E_DvidList.LaserIrradiationTime
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strLaserTime$)
            End If
        
            ' ?ーザー??ファイ?名
        Case E_DvidList.LaserProcessingFile
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strLaserFilename$)
            End If
        
            ' ?ーザー周波?
        Case E_DvidList.LaserFrequency
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strLaserFrequency$)
            End If
        
            ' ?ーザー?期出力値
        Case E_DvidList.LaserInitialPower
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strLaserInitialPower$)
            End If
        
            ' Del. 2015/11/19 by Y.Tanabe ***>
            '' ﾋﾟｰﾙ???ｳｴ?z?圧最大値
            'Case E_DvidList.TableAdsorptionPressureMaximum
            '    DVID(eDVID) = Empty
            '    If intBatchNum% > 0 And intSlotNum% > 0 Then
            '        DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).intPressureMax%
            '    End If
            '
            '' ﾋﾟｰﾙ???ｳｴ?z?圧最小値
            'Case E_DvidList.TableAdsorptionPressureMinimum
            '    DVID(eDVID) = Empty
            '    If intBatchNum% > 0 And intSlotNum% > 0 Then
            '        DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).intPressureMin%
            '    End If
            '
            '' 厚み測定?果 内周(um) １～８
            'Case E_DvidList.ThicknessInner
            '    DVID(eDVID) = Empty
            '    If intBatchNum% > 0 And intSlotNum% > 0 Then
            '        For Lp1& = 0 To 7
            '            strWork$ = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strThickness(eThickness.eInner1 + Lp1&))
            '            DVID(eDVID, Lp1&, 8) = strWork$
            '        Next Lp1&
            '    Else
            '        For Lp1& = 0 To 7
            '            DVID(eDVID, Lp1&) = Empty
            '        Next Lp1&
            '    End If
            '
            '' 厚み測定?果 外周(um) １～８
            'Case E_DvidList.ThicknessOuter
            '    DVID(eDVID) = Empty
            '    If intBatchNum% > 0 And intSlotNum% > 0 Then
            '        For Lp1& = 0 To 7
            '            strWork$ = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strThickness(eThickness.eOuter1 + Lp1&))
            '            DVID(eDVID, Lp1&, 8) = strWork$
            '        Next Lp1&
            '    Else
            '        For Lp1& = 0 To 7
            '            DVID(eDVID, Lp1&) = Empty
            '        Next Lp1&
            '    End If
            '
            '' 厚み測定?果 内周平均(um)
            'Case E_DvidList.ThicknessInnerAverage
            '    DVID(eDVID) = Empty
            '    If intBatchNum% > 0 And intSlotNum% > 0 Then
            '        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strThickness(eThickness.eInnerAve))
            '    End If
            '
            '' 厚み測定?果 外周平均(um)
            'Case E_DvidList.ThicknessOuterAverage
            '    DVID(eDVID) = Empty
            '    If intBatchNum% > 0 And intSlotNum% > 0 Then
            '        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strThickness(eThickness.eOuterAve))
            '    End If
            '
            '' 厚み測定?果 補正値(um)
            'Case E_DvidList.ThicknessCorrection
            '    DVID(eDVID) = Empty
            '    If intBatchNum% > 0 And intSlotNum% > 0 Then
            '        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strThickness(eThickness.eCorrection))
            '    End If
            ' <***
        
            ' 偏芯ｵﾌｾｯﾄX(±9.99mm)
        Case E_DvidList.WaferOffsetX
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strAlingHistory(1))
            End If
        
            ' 偏芯ｵﾌｾｯﾄY(±9.99mm)
        Case E_DvidList.WaferOffsetY

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strAlingHistory(2))
            End If
        
            ' Ins. 2015/11/19 by Y.Tanabe ***>
        Case E_DvidList.LSTableAdsorptionMin_Wafer To E_DvidList.LSTableAdsorptionMax_Frame

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                lngIndex& = CLng(eDVID) - E_DvidList.LSTableAdsorptionMin_Wafer + 1
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strLaserHistory(lngIndex&))
            End If
        
        Case E_DvidList.PLTableAdsorptionMin_Wafer To E_DvidList.PLTableAdsorptionMax_Frame

            If intBatchNum% > 0 And intSlotNum% > 0 Then
                lngIndex& = CLng(eDVID) - E_DvidList.PLTableAdsorptionMin_Wafer + 1
                DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strPeelHistory(lngIndex&))
            End If

            ' <***
        
            ' 基板ID (WaferID Or GlassID)
        Case E_DvidList.SubstID
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.WaferGlass
                        Debug.Print "Error : E_DvidList.SubstID"

                    Case E_SubstType.Wafer
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strWaferID$)
            
                    Case E_SubstType.Glass
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strGlassID$)
                End Select

            End If
    
            ' 基板取り出し?ケーシ??
        Case E_DvidList.SubstSource
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.WaferGlass
                        Debug.Print "Error : E_DvidList.SubstSource"

                    Case E_SubstType.Wafer
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstSource$)
            
                    Case E_SubstType.Glass
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstSource$)
                End Select

            End If
    
            ' 基板回収?ケーシ??
        Case E_DvidList.SubstDestination
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.WaferGlass
                        Debug.Print "Error : E_DvidList.SubstDestination"

                    Case E_SubstType.Wafer
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstDestination$)
            
                    Case E_SubstType.Glass
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstDestination$)
                End Select

            End If
    
            ' 基板?ケーシ???歴
        Case E_DvidList.SubstHistory

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.WaferGlass
                        Debug.Print "Error : E_DvidList.SubstHistory"

                    Case E_SubstType.Wafer
                        strWork$ = g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstHistory$
            
                    Case E_SubstType.Glass
                        strWork$ = g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstHistory$
                End Select
            
                lngListClass& = GetDVIDListClass(eDVID)
            
                Set pWork = New StringListClass
                pWork.Delimiter = "|"
                Set pList = New StringListClass
            
                pList.CommaText = strWork$
            
                lngCount2& = pList.Count

                If lngCount2& > 0 Then
                    ' ﾘｻｲｽ?
                    Call Resize_DVID(eDVID, lngCount2& * lngListClass&)
                
                    For Lp1& = 0 To lngCount2& - 1
                    
                        pWork.CommaText = pList.Strings(Lp1&)
                        lngCount3& = pWork.Count

                        If lngCount3& = 2 Then
                            DVID(eDVID, lngIndex) = pWork.Strings(0)
                            DVID(eDVID, lngIndex + 1) = pWork.Strings(1)
                            DVID(eDVID, lngIndex + 2) = ""
                            lngIndex = lngIndex + 3
                        
                        ElseIf lngCount3& = 3 Then
                            DVID(eDVID, lngIndex) = pWork.Strings(0)
                            DVID(eDVID, lngIndex + 1) = pWork.Strings(1)
                            DVID(eDVID, lngIndex + 2) = pWork.Strings(2)
                            lngIndex = lngIndex + 3
                        End If
                    
                    Next Lp1&

                Else
                    Call Resize_DVID(eDVID, 0)
                End If
            
                Set pWork = Nothing
                Set pList = Nothing
            
            Else
                Call Resize_DVID(eDVID, 0)

            End If
    
            ' 基板?ケーシ??ID(SOSM状態遷移で使用する)
        Case E_DvidList.SubstSubstLocID
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.WaferGlass
                        Debug.Print "Error : E_DvidList.SubstSubstLocID"

                    Case E_SubstType.Wafer
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstLocID$)
            
                    Case E_SubstType.Glass
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstLocID$)
                End Select

            End If
    
            ' 基板?ットID
        Case E_DvidList.SubstLotID
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.WaferGlass
                        Debug.Print "Error : E_DvidList.SubstLotID"

                    Case E_SubstType.Wafer
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstLotID$)
            
                    Case E_SubstType.Glass
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstLotID$)
                End Select

            End If
    
            ' 基板ステータス
        Case E_DvidList.SubstMtrlStatus
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.WaferGlass
                        Debug.Print "Error : E_DvidList.SubstMtrlStatus"

                    Case E_SubstType.Wafer
                        DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.lngSubstMtrlStatus&

                    Case E_SubstType.Glass
                        DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.lngSubstMtrlStatus&
                End Select

            End If
        
            ' 基板プ?セス状態
        Case E_DvidList.SubstProcState
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.WaferGlass
                        Debug.Print "Error : E_DvidList.SubstProcState"

                    Case E_SubstType.Wafer
                        DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.lngSubstProcState&

                    Case E_SubstType.Glass
                        DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.lngSubstProcState&
                End Select

            End If
    
            ' 基板状態
        Case E_DvidList.SubstState
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                ' Ins. 2015/03/30 by Y.Tanabe ***>
                ' At Destination -> Extinctionの場?は、2(AT DESTINATION)で報?する(Infineon仕様)
                If eDataID = E_EventCtrlDATAID.SOSM07 Then
                    DVID(eDVID) = CLng(E_SubstState.AtDestination)  ' 2:AT DESTINATION
                Else

                    ' <***
                    Select Case intSubstrate%

                        Case E_SubstType.WaferGlass
                            Debug.Print "Error : E_DvidList.SubstState"

                        Case E_SubstType.Wafer
                            DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.lngSubstState&

                        Case E_SubstType.Glass
                            DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.lngSubstState&
                    End Select

                End If
            End If
        
            ' 基板タイプ
        Case E_DvidList.SubstType
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.WaferGlass
                        Debug.Print "Error : E_DvidList.SubstType"

                    Case E_SubstType.Wafer
                        DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.lngSubstType&

                    Case E_SubstType.Glass
                        DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.lngSubstType&
                End Select

            End If
        
            ' 基板の使用方法
        Case E_DvidList.SubstUsage
            DVID(eDVID) = 0         ' Infineon仕様 "0:PRODUCT" 固定とする
    
            ' Ins. 2015/11/11 by Y.Tanabe ***>
            ' 基板ID読取ステータス
        Case E_DvidList.SubstIDStatus
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.Wafer
                        DVID(eDVID) = g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.lngSubstReadingState&
                End Select

            End If
        
            ' FrameID読取データ
        Case E_DvidList.AcquiredID
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.Wafer
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strFrameID_OCR$)
                End Select

            End If
        
            ' WaferID読取データ
        Case E_DvidList.AcquiredID2
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.Wafer
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strWaferID_OCR$)
                End Select

            End If
    
            ' QRコード読取データ
        Case E_DvidList.AcquiredID3
            DVID(eDVID) = Empty

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.Glass
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strQRCode_OCR$)
                End Select

            End If
    
            ' 基板ID一?
        Case E_DvidList.SubstIDList

            If intBatchNum% > 0 Then

                For Lp2% = 1 To DEF_HOST_WORK_MAX%
                    strWork$ = ""

                    Select Case intSubstrate%

                        Case E_SubstType.Wafer
                            strWork$ = Trim$(g_typBatData(intBatchNum%).typWafer(Lp2%).strWaferID$)

                        Case E_SubstType.Glass
                            strWork$ = Trim$(g_typBatData(intBatchNum%).typWafer(Lp2%).strGlassID$)
                    End Select

                    DVID(eDVID, Lp2% - 1) = strWork$
                Next Lp2%

            End If
    
            ' 基板取り出し?ケーシ??一?
        Case E_DvidList.SubstSourceList

            If intBatchNum% > 0 Then

                For Lp2% = 1 To DEF_HOST_WORK_MAX%
                    strWork$ = ""

                    Select Case intSubstrate%

                        Case E_SubstType.Wafer
                            strWork$ = Trim$(g_typBatData(intBatchNum%).typWafer(Lp2%).typSubstWafer.strSubstSource$)

                        Case E_SubstType.Glass
                            strWork$ = Trim$(g_typBatData(intBatchNum%).typWafer(Lp2%).typSubstGlass.strSubstSource$)
                    End Select

                    DVID(eDVID, Lp2% - 1) = strWork$
                Next Lp2%

            End If
    
            ' 基板回収?ケーシ??一?
        Case E_DvidList.SubstDestinationList

            If intBatchNum% > 0 Then

                For Lp2% = 1 To DEF_HOST_WORK_MAX%
                    strWork$ = ""

                    Select Case intSubstrate%

                        Case E_SubstType.Wafer
                            strWork$ = Trim$(g_typBatData(intBatchNum%).typWafer(Lp2%).typSubstWafer.strSubstDestination$)

                        Case E_SubstType.Glass
                            strWork$ = Trim$(g_typBatData(intBatchNum%).typWafer(Lp2%).typSubstGlass.strSubstDestination$)
                    End Select

                    DVID(eDVID, Lp2% - 1) = strWork$
                Next Lp2%

            End If
    
            ' 基板?ケーシ??ID一?
        Case E_DvidList.SubstLocIDList

            If intBatchNum% > 0 Then

                For Lp2% = 1 To DEF_HOST_WORK_MAX%
                    strWork$ = ""

                    Select Case intSubstrate%

                        Case E_SubstType.Wafer
                            strWork$ = Trim$(g_typBatData(intBatchNum%).typWafer(Lp2%).typSubstWafer.strSubstLocID$)

                        Case E_SubstType.Glass
                            strWork$ = Trim$(g_typBatData(intBatchNum%).typWafer(Lp2%).typSubstGlass.strSubstLocID$)
                    End Select

                    If strWork$ <> "" Then
                        DVID(eDVID, Lp2% - 1) = strWork$
                    End If

                Next Lp2%

            End If
    
            ' 基板ステータス一?
        Case E_DvidList.SubstMtrlStatusList

            If intBatchNum% > 0 Then

                For Lp2% = 1 To DEF_HOST_WORK_MAX%
                    intWork% = 0

                    Select Case intSubstrate%

                        Case E_SubstType.Wafer
                            intWork% = CInt(g_typBatData(intBatchNum%).typWafer(Lp2%).typSubstWafer.lngSubstMtrlStatus)

                        Case E_SubstType.Glass
                            intWork% = CInt(g_typBatData(intBatchNum%).typWafer(Lp2%).typSubstGlass.lngSubstMtrlStatus)
                    End Select

                    DVID(eDVID, Lp2% - 1) = intWork%
                Next Lp2%

            End If
    
            ' 基板ステータス一?
        Case E_DvidList.SubstLocID

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.WaferGlass
                        Debug.Print "Error : E_DvidList.SubstLocID"

                    Case E_SubstType.Wafer
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstLocID$)
            
                    Case E_SubstType.Glass
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstLocID$)
                End Select

            End If

            ' 基板?ケーシ??状態
        Case E_DvidList.SubstLocState

            If intBatchNum% > 0 And intSlotNum% > 0 Then

                Select Case intSubstrate%

                    Case E_SubstType.WaferGlass
                        Debug.Print "Error : E_DvidList.SubstLocState"

                    Case E_SubstType.Wafer
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.lngSubstLocState&)
            
                    Case E_SubstType.Glass
                        DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.lngSubstLocState&)
                End Select

            End If
    
            ' 基板ID(UNOCCUPIEDの?は"":文??ゼ?とする)
        Case E_DvidList.SubstLocSubstID

            If eDataID = E_EventCtrlDATAID.SLSM02 Then
                DVID(eDVID) = Empty
            Else

                If intBatchNum% > 0 And intSlotNum% > 0 Then

                    Select Case intSubstrate%

                        Case E_SubstType.WaferGlass
                            Debug.Print "Error : E_DvidList.SubstLocSubstID"

                        Case E_SubstType.Wafer
                            ' Rep. 2015/12/08 by Y.Tanabe ***>
                            'DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstLocSubstID$)
                            DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strWaferID$)
                            ' <***
                
                        Case E_SubstType.Glass
                            ' Rep. 2015/12/08 by Y.Tanabe ***>
                            'DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstLocSubstID$)
                            DVID(eDVID) = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strGlassID$)
                            ' <***
                    End Select

                End If
            End If

            'akliu20240823 insert
        Case E_DvidList.PL3330PA

            If eDataID = E_EventCtrlDATAID.PeelCCDResult Then
                DVID(eDVID) = Trim$(g_typCVX.Peel3330PA)
            Else
                DVID(eDVID) = Empty
            End If

        Case E_DvidList.PL3331PD

            If eDataID = E_EventCtrlDATAID.PeelCCDResult Then
                DVID(eDVID) = Trim$(g_typCVX.Peel3331PD)
            Else
                DVID(eDVID) = Empty
            End If

        Case E_DvidList.PL3332IV

            If eDataID = E_EventCtrlDATAID.PeelCCDResult Then
                DVID(eDVID) = Trim$(g_typCVX.Peel3332IV)
            Else
                DVID(eDVID) = Empty
            End If

        Case E_DvidList.PL3333DF

            If eDataID = E_EventCtrlDATAID.PeelCCDResult Then
                DVID(eDVID) = Trim$(g_typCVX.Peel3333DF)
            Else
                DVID(eDVID) = Empty
            End If

    End Select
                              
End Sub

' ---------------------------------------------------------------------------
' 関数名：PadRight_Space
' 機  能：指定文字数になるまで右側を空白" "で埋める
' 引  数：String    : 変換する文字列
'       ：Long      : 空白で埋める文字数
' 戻り値：変換した文字列
' ---------------------------------------------------------------------------
Private Function PadRight_Space(ByVal strData As String, ByVal lngLen As Long) As String
    Dim strRet      As String
    
    If lngLen& > 0 Then
        strRet$ = Left$(Trim$(strData$) & Space(lngLen&), lngLen&)
    Else
        strRet$ = strData$
    End If
    
    PadRight_Space = strRet$

End Function

' ---------------------------------------------------------------------------
' 関数名：PadLeft_Zero
' 機  能：指定文字数になるまで左側を"0"で埋める
' 引  数：String    : 変換する文字列
'       ：Long      : "0"で埋める文字数
' 戻り値：変換した文字列
' ---------------------------------------------------------------------------
Private Function PadLeft_Zero(ByVal lngData As Long, ByVal lngLen As Long) As String
    Dim strRet      As String
    
    If lngLen& > 0 Then
        strRet$ = Format$(lngData&, String(lngLen&, "0"))
    Else
        strRet$ = CStr(lngData)
    End If
    
    PadLeft_Zero = strRet$
    
End Function

' ---------------------------------------------------------------------------
' 関数名：GetDataIDString
' 機  能：指定したCEIDに対応するDataIDを取得する
' 引  数：Long      : CEID
' 戻り値：DATAID文字列
' ---------------------------------------------------------------------------
Public Function GetDataIDString(ByVal lngCeid As Long) As String
    Dim lngCount        As Long
    Dim Lp1             As Long
    Dim lngItem         As Long
    Dim strItem         As String
    Dim strRet          As String
    Dim pListDataID     As DataidFolder
    Dim pOpal           As OpalClass
    
    strRet$ = ""
    
    Set pOpal = New OpalClass
    Set pListDataID = Me.ListDATAID
    
    lngCount& = pListDataID.UnitCount
    For Lp1& = 0 To lngCount& - 1
        strItem$ = pListDataID.UnitByIndex(Lp1&).CeidName(0)
        lngItem& = pOpal.CLngDef(strItem$)
        If lngItem& <> 0 And lngCeid = lngItem& Then
            strRet$ = pListDataID.UnitByIndex(Lp1&).IDString
            Exit For
        End If
    Next Lp1&
    
    Set pOpal = Nothing
    Set pListDataID = Nothing
    
    GetDataIDString$ = strRet$

End Function

' ---------------------------------------------------------------------------
' 関数名：IsExistsDataID
' 機  能：指定したDataIDが存在するかどうか判定する
' 引  数：String    : DataID
' 戻り値：結果
' ---------------------------------------------------------------------------
Private Function IsExistsDataID(ByVal strDataID As String) As Boolean
    Dim lngCount        As Long
    Dim Lp1             As Long
    Dim blnRet          As Boolean
    Dim strID           As String
    Dim pListDataID     As DataidFolder
    Dim pOpal           As OpalClass
    
    Set pOpal = New OpalClass
    Set pListDataID = Me.ListDATAID
    lngCount& = pListDataID.UnitCount
    
    blnRet = False
    For Lp1& = 0 To lngCount& - 1
        strID$ = pListDataID.UnitByIndex(Lp1&).IDString
        If strDataID$ = strID$ Then
            blnRet = True
            Exit For
        End If
    Next Lp1&
    
    Set pOpal = Nothing
    Set pListDataID = Nothing
    
    IsExistsDataID = blnRet
    
End Function

' Ins. 2015/11/13 by Y.Tanabe ***>
' ---------------------------------------------------------------------------
' 関数名：Get_ECIDValue
' 機  能：ECIDの値を取得する
' 引  数：Long    : ECID
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub Set_ECIDValue(ByVal lngEcid As Long)
                               
    ECID(lngEcid) = g_clsEcidCtrl.ECID(lngEcid)
                              
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ECID
' 引   数：Long       : ECID
'          Long       : ｲﾝﾃﾞｯｸｽ (拡張予約、現在は0のみ有効)
' 入   力：ECIDが示す変数の値
' ===========================================================================
Public Property Let ECID(ByVal lngEcid As Long, _
                         Optional ByVal lngIndex As Long = 0, _
                         Optional ByVal lngSize As Long = 0, _
                         ByVal vntVal As Variant)
    Dim pUnit   As ItemUnit

    Set pUnit = Me.ListVID.UnitByVID(CStr(lngEcid)).Unit
    If Not (pUnit Is Nothing) Then
        If lngSize& > 0 Then
            If lngSize& <> pUnit.Count Then
                Call pUnit.Resize(lngSize)
            End If
        End If
        With pUnit
            If .IsString Then
                .Value(lngIndex) = CStr(vntVal)
            ElseIf .IsNumeric Then
                If IsEmpty(vntVal) Then
                    .Value(lngIndex) = Empty
                Else
                    .Value(lngIndex) = CLng(vntVal)
                End If
            ElseIf .IsFloat Then
                .Value(lngIndex) = CDbl(vntVal)
            End If
        End With
    End If
    Set pUnit = Nothing

End Property
' <***
' allen 20180911 STEvent = Station Event 120 SECS
Public Sub HostEvent_STEvent(ByVal strSTEvent As String)

        Call SetHostEvent(strSTEvent)
    
End Sub
