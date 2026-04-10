VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "RecoveryManage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ﾘｶﾊﾞﾘ動作制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：RecoveryManage.cls
' ﾌｧｲﾙの説明：ﾘｶﾊﾞﾘ動作の制御機能を提供するﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/03/30 By H.Tokieda.   設計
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
Private Const MDEF_MAX_RETRY        As Integer = 100        ' ﾘﾄﾗｲ設定上限値
Private Const MDEF_MAX_WAIT         As Long = 100000        ' 待機時間上限値
Private Const MDEF_ITEM_COUNT       As Integer = 5          ' 待機時間上限値

Public Enum E_RecoveryProcType      ' 復旧処理型を示す列挙値
    erpt_Peel                       ' ﾋﾟｰﾙ開始位置異常
    erpt_Wafer                      ' ｳｪﾊ偏芯異常
    erpt_QrCode                     ' Qr読取異常
    ' Rep. 2015/11/04 by Y.Tanabe ***>
    'erpt_Notch                      ' ﾉｯﾁ検出異常
    erpt_WaferID                    ' WaferID読取異常
    erpt_FrameID                    ' FrameID読取異常
    ' <***
    erpt_EndPos                     ' ｶｳﾝﾀ
End Enum

Public Enum E_RecoveryAnsType       ' 応答指示型を示す列挙値
    erat_Void = 0                   ' 無効値(未設定用)
    erat_Retry                      ' ﾘﾄﾗｲ指示
    erat_Cancel                     ' ｷｬﾝｾﾙ指示
    erat_Force                      ' 強制続行(Skip)指示
    erat_SignalOff                  ' ｼｸﾞﾅﾙｵﾌ(ﾘﾄﾗｲ回数のﾘｾｯﾄを伴うﾘﾄﾗｲ)
End Enum

Public Enum E_RecoveryStepType     ' ﾘｶﾊﾞﾘ制御のｽﾃｯﾌﾟ番号を示す列挙値
    erst_WaitNg = 0                 ' 待機中かどうか？
    erst_DispDlg                    ' 画面を出す
    erst_WaitAnsLocal               ' ﾛｰｶﾙで選択されたかどうか？
    erst_NoticeCancel               ' PLCへｷｬﾝｾﾙ通知
    erst_NoticeForce                ' PLCへ続行通知
    erst_NoticeRetry                ' PLCへﾘﾄﾗｲ通知
    erst_CheckRetryCount            ' リトライ設定が有効?
    erst_ReportNg                   ' NGをﾎｽﾄに報告
    erst_WaitAckcRemote             ' ﾎｽﾄからの指示待ち
    erst_WaitAnsRemote              ' ﾘﾓｰﾄで選択されたかどうか？
    erst_CheckDefault               ' 規定値動作で選択されたかどうか？
    ' Ins. 2015/12/07 by Y.Tanabe ***>
    erst_HostVerification           ' HOST照合待ち
    ' <***
    erst_WaitRelease                ' 完了待機
End Enum

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private m_clsOpal                   As OpalClass            ' 汎用Opalｸﾗｽ
Private m_clsWdt                    As TimeScaleClass       ' WatchDogTimer
Private Fm_intMaxRetry              As Integer              ' ﾘﾄﾗｲ回数          ' ﾌｧｲﾙ保存ｱﾘ
Private Fm_intRetryCount            As Integer              ' 現在のﾘﾄﾗｲ回数
Private Fm_lngWaitTime              As Long                 ' 待機時間          ' ﾌｧｲﾙ保存ｱﾘ
Private Fm_enmProcType              As E_RecoveryProcType   ' 復旧処理型        ' ﾌｧｲﾙ保存ｱﾘ
Private Fm_enmStep                  As E_RecoveryStepType   ' 現在のｽﾃｯﾌﾟ状態
Private Fm_enmSelectAns             As E_RecoveryAnsType    ' 選択された応答指示
Private Fm_enmDefaultAns            As E_RecoveryAnsType    ' ﾃﾞﾌｫﾙﾄ応答指示    ' ﾌｧｲﾙ保存ｱﾘ
Private Fm_blnRelease               As Boolean              ' NG発生解除条件ﾌﾗｸﾞ
Private Fm_blnNgFlag                As Boolean              ' NG発生中ﾌﾗｸﾞ
Private WithEvents dlgRecovery      As frmMsgDialog         ' ﾘｶﾊﾞﾘｰﾀﾞｲｱﾛｸﾞ
Attribute dlgRecovery.VB_VarHelpID = -1
Private m_clsRcmdWdt                As New TimeScaleClass   ' T9用ﾀｲﾏ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：AnsType
' 入   力：復旧指示型
' ===========================================================================
Public Property Let AnsType(ByVal enmAnsType As E_RecoveryAnsType)
    
    If Fm_enmSelectAns <> enmAnsType Then
        Fm_enmSelectAns = enmAnsType
        Call zsubLog("AnsType", "DlgMode:[" & Fm_enmProcType & "], SelectAns:[" & enmAnsType & "]")
    End If
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：StepStatus
' 出   力：現在ｽﾃｯﾌﾟの取得
' ===========================================================================
Public Property Get StepStatus() As E_RecoveryStepType

    StepStatus = Fm_enmStep
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：AnsType
' 出   力：復旧指示型
' ===========================================================================
Public Property Get AnsType() As E_RecoveryAnsType

    AnsType = Fm_enmSelectAns
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ProcType
' 入   力：復旧処理型
' ===========================================================================
Public Property Let ProcType(ByVal enmProcType As E_RecoveryProcType)
    
    ' Rep. 2015/11/04 by Y.Tanabe ***>
    'If enmProcType = E_RecoveryProcType.erpt_Peel Or _
    '   enmProcType = E_RecoveryProcType.erpt_Wafer Or _
    '   enmProcType = E_RecoveryProcType.erpt_QrCode Or _
    '   enmProcType = E_RecoveryProcType.erpt_Notch Then
    If enmProcType = E_RecoveryProcType.erpt_Peel Or _
       enmProcType = E_RecoveryProcType.erpt_Wafer Or _
       enmProcType = E_RecoveryProcType.erpt_QrCode Or _
       enmProcType = E_RecoveryProcType.erpt_FrameID Or _
       enmProcType = E_RecoveryProcType.erpt_WaferID Then
    ' <***
        ' set
        Fm_enmProcType = enmProcType
    Else
        ' log
        Call zsubLog("ProcType", "SetProcType:[" & enmProcType & "]", True)
    End If

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ProcType
' 出   力：復旧処理型
' ===========================================================================
Public Property Get ProcType() As E_RecoveryProcType

    ProcType = Fm_enmProcType
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：MaxRetry
' 入   力：ﾘﾄﾗｲ回数制限値
' ===========================================================================
Public Property Let MaxRetry(ByVal intMaxRetry As Integer)
    
    If 0 < intMaxRetry% And intMaxRetry% <= MDEF_MAX_RETRY% Then
        Fm_intMaxRetry% = intMaxRetry%
    End If
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：MaxRetry
' 出   力：ﾘﾄﾗｲ回数制限値
' ===========================================================================
Public Property Get MaxRetry() As Integer

    MaxRetry% = Fm_intMaxRetry%
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：NgFlag
' 入   力：Ng発生中ﾌﾗｸﾞ
' ===========================================================================
Public Property Let NgFlag(ByVal blnNgFag As Boolean)
    
    Fm_blnNgFlag = blnNgFag

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：NgFlag
' 出   力：Ng発生中ﾌﾗｸﾞ
' ===========================================================================
Public Property Get NgFlag() As Boolean

    NgFlag = Fm_blnNgFlag
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Release
' 入   力：待機解除条件ﾌﾗｸﾞ
' ===========================================================================
Public Property Let Release(ByVal blnRelease As Boolean)

    Fm_blnRelease = blnRelease
    Call Me.Reset(False)

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Release
' 出   力：待機解除条件ﾌﾗｸﾞ
' ===========================================================================
Public Property Get Release() As Boolean

    Release = Fm_blnRelease
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LoadFromList
' 機  能：保持ﾌﾗｸﾞをﾘｾｯﾄする
' 引  数：String : 設定ﾌｧｲﾙ名
' 戻り値：結果 : 正常時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LoadFromFile(ByVal strFilename As String) As Long
    
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim lngCount    As Long
    Dim lngLp       As Long
    Dim strLog      As String
    Dim pFile       As New StringListClass
    Dim pLine       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet& = -1
    strLog$ = "LoadFromFile"
    
    If Trim(strFilename$) = "" Then
        ' ﾌｧｲﾙ名異常
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    Call pFile.Clear
    Call pFile.LoadFromFile(strFilename$)
    lngCount& = pFile.Count&
    If lngCount& < 1 Then
        ' ﾌｧｲﾙ取得異常
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    lngLp& = 0
    Do While lngLp& < lngCount&
        pLine.CommaText$ = pFile.Strings$(lngLp&)
        lngAns& = LoadFromList&(pLine)
        If lngAns& <> 0 Then
            Call zsubLog(strLog$, "Ans:[" & lngAns& & "], Line:[" & lngLp& & "], File:[" & strFilename$ & "]", True)
            lngRet& = -4
            GoTo ExitFunc
        End If
        lngLp& = lngLp& + 1
    Loop
    
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], File:[" & strFilename$ & "]", True)
        Call Me.ExecRelease
    End If
    On Error GoTo 0
    LoadFromFile& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LoadFromList
' 機  能：保持ﾌﾗｸﾞをﾘｾｯﾄする
' 引  数：StringListClass : ﾘﾄﾗｲﾘｾｯﾄﾌﾗｸﾞ
' 戻り値：結果 : 正常時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LoadFromList(ByRef pConfig As StringListClass) As Long
    
    Dim lngRet  As Long
    Dim lngWork As Long
    Dim intLp   As Integer
    Dim strLog  As String
    Dim strWork As String
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet& = -1
    strLog$ = "LoadFromList"
    
    If pConfig Is Nothing Then
        ' ﾘｽﾄ異常
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    If pConfig.Count& <> MDEF_ITEM_COUNT% Then
        ' ﾘｽﾄ行数異常
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    intLp% = 0
    Do While intLp% < MDEF_ITEM_COUNT%
        strWork$ = pConfig.Strings$(intLp%)
        lngWork& = m_clsOpal.CLngDef&(strWork$, -1)
        If intLp% = 0 Then
            If lngWork& < 0 Or E_RecoveryProcType.erpt_EndPos <= lngWork& Then
                ' ﾘｶﾊﾞﾘ処理ｱｲﾃﾑ種別,eNum範囲異常
                lngRet& = -4
                GoTo ExitFunc
            End If
        
        ElseIf intLp% = 1 Then
            If lngWork& <= 0 Or E_RecoveryAnsType.erat_Force < lngWork& Then
                ' ﾃﾞﾌｫﾙﾄ動作,eNum範囲異常
                lngRet& = -5
                GoTo ExitFunc
            End If
        
        Else
            If lngWork& < 0 Then
                ' 数字として判定,ﾘﾄﾗｲ最大回数異常or待機時間異常
                lngRet& = -6
                GoTo ExitFunc
            End If
        
        End If
    
        intLp% = intLp% + 1
    Loop
    
    ' 取得値のｾｯﾄ
    Fm_enmProcType = m_clsOpal.CLngDef&(pConfig.Strings$(0))
    Fm_enmDefaultAns = m_clsOpal.CLngDef&(pConfig.Strings$(1))
    Fm_intMaxRetry% = m_clsOpal.CIntDef%(pConfig.Strings$(2))
    Fm_lngWaitTime& = m_clsOpal.CLngDef&(pConfig.Strings$(3))
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, , True)
        Call Me.ExecRelease
    End If
    On Error GoTo 0
    LoadFromList& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Reset
' 機  能：保持ﾌﾗｸﾞをﾘｾｯﾄする
' 引  数：Boolean : ﾘﾄﾗｲﾘｾｯﾄﾌﾗｸﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Reset(Optional ByVal blnRetry As Boolean = False)

    Fm_enmStep = E_RecoveryStepType.erst_WaitNg
    Me.AnsType = E_RecoveryAnsType.erat_Void
    Me.NgFlag = False
    Fm_blnRelease = False
    '
    If blnRetry Then
        ' ﾘﾄﾗｲﾌﾗｸﾞがｵﾝの時はﾘﾄﾗｲｶｳﾝﾄをﾘｾｯﾄしない
        Fm_intRetryCount% = Fm_intRetryCount% + 1
    Else
        ' ﾘﾄﾗｲﾌﾗｸﾞがｵﾌの時はﾘﾄﾗｲｶｳﾝﾄをﾘｾｯﾄする
        Fm_intRetryCount% = 0
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecRelease
' 機  能：保持ﾌﾗｸﾞをﾘｾｯﾄする
' 引  数：Boolean : ﾘﾄﾗｲﾘｾｯﾄﾌﾗｸﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ExecRelease()

    Call Me.Reset(False)
    Fm_intMaxRetry% = 0
    Fm_enmProcType = 0
    Fm_enmDefaultAns = E_RecoveryAnsType.erat_Void
    Fm_blnRelease = False
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ProcessEvent
' 機  能：ﾘｶﾊﾞﾘ動作のｽﾃｯﾌﾟ管理を行う
' 引  数：なし
' 戻り値：Long : 結果: 正常時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ProcessEvent() As Long
    
    Dim intBatchNum As Integer
    Dim intSlotNum  As Integer
    Dim lngAns      As Long
    Dim lngRet      As Long
    Dim lngValue1   As Long
    Dim lngValue2   As Long
    Dim strLog      As String
    Dim enmOnLine   As E_HostControlStatus
    Dim enmNextStep As E_RecoveryStepType
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "ProcessEvent"
    lngRet& = -1
    
    If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or _
       g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
        If g_clsSemiControl.Status_HostLine = E_HostLineStatus.ehls_OnLine Then
            ' ｵﾝﾗｲﾝﾘﾓｰﾄ,ﾛｰｶﾙ状態の取得
            enmOnLine = g_clsSemiControl.Status_HostCtrl
        End If
    End If
    
    Select Case Fm_enmStep
    
        Case E_RecoveryStepType.erst_WaitNg
            ' ｴﾗｰ発生待機
            If Fm_blnNgFlag Then
                ' Ins. 2015/12/08 by Y.Tanabe ***>
                If Fm_enmProcType = E_RecoveryProcType.erpt_Peel Then
                    m_clsRcmdWdt.Limit& = g_clsEcidFolder.UnitByName(CStr(E_EcidList.PeelRecoveryWait)).lngValue& * 1000        ' ﾘﾓｰﾄ指示待ちﾘﾐｯﾄ
                    Me.MaxRetry = g_clsEcidFolder.UnitByName(CStr(E_EcidList.PeelRecoveryType)).lngValue&
                
                ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_Wafer Then
                    m_clsRcmdWdt.Limit& = g_clsEcidFolder.UnitByName(CStr(E_EcidList.ALRecoveryWait)).lngValue& * 1000          ' ﾘﾓｰﾄ指示待ちﾘﾐｯﾄ
                    Me.MaxRetry = g_clsEcidFolder.UnitByName(CStr(E_EcidList.ALRecoveryType)).lngValue&
                
                ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_QrCode Then
                    m_clsRcmdWdt.Limit& = g_clsEcidFolder.UnitByName(CStr(E_EcidList.QRRecoveryWait)).lngValue& * 1000          ' ﾘﾓｰﾄ指示待ちﾘﾐｯﾄ
                    Me.MaxRetry = g_clsEcidFolder.UnitByName(CStr(E_EcidList.QRRecoveryType)).lngValue&
                
                ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_WaferID Then
                    m_clsRcmdWdt.Limit& = g_clsEcidFolder.UnitByName(CStr(E_EcidList.WaferIDRecoveryWait)).lngValue& * 1000     ' ﾘﾓｰﾄ指示待ちﾘﾐｯﾄ
                    Me.MaxRetry = g_clsEcidFolder.UnitByName(CStr(E_EcidList.WaferIDRecoveryType)).lngValue&
                
                ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_FrameID Then
                    m_clsRcmdWdt.Limit& = g_clsEcidFolder.UnitByName(CStr(E_EcidList.FrameIDRecoveryWait)).lngValue& * 1000     ' ﾘﾓｰﾄ指示待ちﾘﾐｯﾄ
                    Me.MaxRetry = g_clsEcidFolder.UnitByName(CStr(E_EcidList.FrameIDRecoveryType)).lngValue&
                End If
                ' <***
            
                ' ｵﾝﾗｲﾝ状態ﾁｪｯｸﾌﾗｸﾞへ
                If enmOnLine = E_HostControlStatus.ehcs_ModeRemote Then
                    ' ﾘﾓｰﾄ時 :
                    enmNextStep = E_RecoveryStepType.erst_ReportNg  'E_RecoveryStepType.erst_CheckRetryCount
                Else
                    ' ｵﾌﾗｲﾝ時 :
                    enmNextStep = E_RecoveryStepType.erst_DispDlg
                End If
                ' log
                Call zsubLog(strLog$, "Recovery step processing start: TypeNo: [" & Fm_enmProcType & "]", False)
            End If
            
        Case E_RecoveryStepType.erst_DispDlg
            ' 画面を出す
            Call zsubDispDlg
                enmNextStep = E_RecoveryStepType.erst_WaitAnsLocal
            
        Case E_RecoveryStepType.erst_WaitAnsLocal
            ' ﾛｰｶﾙで選択されたかどうか?
            If Me.AnsType = E_RecoveryAnsType.erat_Cancel Then
                ' ｷｬﾝｾﾙ選択動作へ
                enmNextStep = E_RecoveryStepType.erst_NoticeCancel
                
            ElseIf Me.AnsType = E_RecoveryAnsType.erat_Force Then
                ' 強制続行選択動作へ
                enmNextStep = E_RecoveryStepType.erst_NoticeForce
                
            ElseIf Me.AnsType = E_RecoveryAnsType.erat_Retry Then
                ' ﾘﾄﾗｲ選択動作へ
                enmNextStep = E_RecoveryStepType.erst_NoticeRetry
                
            ElseIf Me.AnsType = E_RecoveryAnsType.erat_SignalOff Then
                If Not dlgRecovery Is Nothing Then
                    ' メッセージダイアログを閉じる
                    Call dlgRecovery.HideMessageDialog
                End If
                Call zsubLog(strLog$, "Detection of recovery request OFF (next release): TypeNo: [" & Fm_enmProcType & "]", False)
                ' ｼｸﾞﾅﾙｵﾌ
                enmNextStep = E_RecoveryStepType.erst_WaitRelease
                
            End If
            
            If IsHostSupport() Then
                Select Case Me.AnsType
                Case E_RecoveryAnsType.erat_Cancel, E_RecoveryAnsType.erat_Force, E_RecoveryAnsType.erat_Retry
                    ' オペレータ操作イベント報告
                    Call SetHostEvent_OperatorCmd(E_OperatorCmd.Recovery_OP)
                End Select
            End If
                        
        Case E_RecoveryStepType.erst_NoticeCancel
             ' PLCへ通知動作 (ｷｬﾝｾﾙ)
            lngAns& = fncRecoveryCancel&(Fm_enmProcType)
            If lngAns& <> 0 Then
                ' 指示ｾｯﾄ失敗 (log)
                Call zsubLog(strLog$, "Ans:[" & lngAns& & "], TypeNo:[" & Fm_enmProcType & "], Step:[" & Fm_enmStep & "]", True)
            End If
            ' log
            Call zsubLog(strLog$, "Recovery step process execution (cancel): TypeNo: [" & Fm_enmProcType & "]", False)
            ' 選択された応答がｷｬﾝｾﾙだった時は WaferUnsettled
            If enmOnLine = E_HostControlStatus.ehcs_ModeRemote Then
                ' fix_op ﾎｽﾄ報告
                
            End If
                ' ﾘｶﾊﾞﾘ処理完了,ﾌﾗｸﾞ開放待機へ
                enmNextStep = E_RecoveryStepType.erst_WaitRelease
        
        Case E_RecoveryStepType.erst_NoticeForce
             ' PLCへ通知動作 (ｽｷｯﾌﾟ)
            lngAns& = fncRecoveryForce&(Fm_enmProcType)
            If lngAns& <> 0 Then
                ' 指示ｾｯﾄ失敗 (log)
                Call zsubLog(strLog$, "Ans:[" & lngAns& & "], TypeNo:[" & Fm_enmProcType & "], Step:[" & Fm_enmStep & "]", True)
            End If
            ' log
            Call zsubLog(strLog$, "Recovery step process execution (skip): TypeNo: [" & Fm_enmProcType & "]", False)
                ' ﾘｶﾊﾞﾘ処理完了,ﾌﾗｸﾞ開放待機へ
                enmNextStep = E_RecoveryStepType.erst_WaitRelease
                
        Case E_RecoveryStepType.erst_NoticeRetry
             ' PLCへ通知動作 (ﾘﾄﾗｲ)
            lngAns& = fncRecoveryRetry&(Fm_enmProcType)
            If lngAns& <> 0 Then
                ' 指示ｾｯﾄ失敗 (log)
                Call zsubLog(strLog$, "Ans:[" & lngAns& & "], TypeNo:[" & Fm_enmProcType & "], Step:[" & Fm_enmStep & "]", True)
            End If
            ' log
            Call zsubLog(strLog$, "Recovery step process execution (retry): TypeNo: [" & Fm_enmProcType & "]", False)
            
            ' ｵﾝﾗｲﾝ状態ﾁｪｯｸﾌﾗｸﾞへ
            If enmOnLine = E_HostControlStatus.ehcs_ModeRemote Then
                ' ﾘﾓｰﾄ時 :
                Call Reset(True) ' ﾘﾄﾗｲﾌﾗｸﾞ/ｵﾝでﾘｾｯﾄ
            Else
                Call Reset(False) ' ﾘﾄﾗｲﾌﾗｸﾞ/ｵﾌでﾘｾｯﾄ
            End If
            
                ' ﾘｶﾊﾞﾘ処理ﾘｾｯﾄ,NG発生待機へ
                enmNextStep = E_RecoveryStepType.erst_WaitNg
            
        Case E_RecoveryStepType.erst_CheckRetryCount
            ' ﾘﾄﾗｲｶｳﾝﾄのﾁｪｯｸ
            If zfunCheckRetryCount Then
                ' 制限範囲内 or ﾘﾄﾗｲ最大設定無
                enmNextStep = E_RecoveryStepType.erst_ReportNg
                
            Else
                ' ﾘﾄﾗｲｵｰﾊﾞｰ
                enmNextStep = E_RecoveryStepType.erst_CheckDefault
            End If
                
            
        Case E_RecoveryStepType.erst_ReportNg
            ' T9ﾀｲﾏを設定する
            
            ' ｵﾝﾗｲﾝﾓｼﾞｭｰﾙにﾘﾓｰﾄｺﾏﾝﾄﾞの待ちを設定する(後にT9切れでS9F13が出ます)
            Call g_clsRemoteCtrl.CreateWaitRcmdSeq((m_clsRcmdWdt.Limit * 1.2))
            
            ' ﾎｽﾄへNG発生報告
            enmNextStep = E_RecoveryStepType.erst_WaitAckcRemote
            
        Case E_RecoveryStepType.erst_WaitAckcRemote
            ' ﾘﾓｰﾄ指示待ち
            If 0 < m_clsRcmdWdt.Limit Then
                If m_clsRcmdWdt.Status Then
                    ' T9ｵｰﾊﾞｰ
                    enmNextStep = E_RecoveryStepType.erst_CheckDefault
                    Call zsubLog(strLog$, "Recovery step wait time exceeded (next prescribed value operation selection): TypeNo: [" & Fm_enmProcType & "]", False)
                End If
            End If
                        
        Case E_RecoveryStepType.erst_WaitAnsRemote
            ' 受信指示のﾁｪｯｸ
            If Fm_enmDefaultAns = E_RecoveryAnsType.erat_Force Then
                ' 強制続行選択動作へ
                enmNextStep = E_RecoveryStepType.erst_NoticeForce
            
            ElseIf Fm_enmDefaultAns = E_RecoveryAnsType.erat_Cancel Then
                ' ｷｬﾝｾﾙ選択動作へ
                enmNextStep = E_RecoveryStepType.erst_NoticeCancel
            
            ElseIf Me.AnsType = E_RecoveryAnsType.erat_Retry Then
                ' ﾘﾄﾗｲ選択動作へ
                enmNextStep = E_RecoveryStepType.erst_NoticeRetry
            End If
            
        Case E_RecoveryStepType.erst_CheckDefault

            Select Case Fm_intMaxRetry%
                 
                 Case 0
                    '即ｷｬﾝｾﾙ
                    enmNextStep = E_RecoveryStepType.erst_NoticeCancel
                    Call zsubLog(strLog$, "Perform recovery step specified value selection (0: No retry setting): TypeNo: [" & Fm_enmProcType & "]", False)
                 
                 Case 1
                    'ﾘﾄﾗｲ1回＋ｷｬﾝｾﾙ
                    ' Rep. 2015/12/08 by Y.Tanabe ***>
                    'If Fm_intRetryCount% <= 1 Then
                    If Fm_intRetryCount% = 0 Then
                    ' <***
                        ' ﾘﾄﾗｲ範囲内
                        enmNextStep = E_RecoveryStepType.erst_NoticeRetry
                        Call zsubLog(strLog$, "Perform recovery step specified value selection (1: next retry): TypeNo: [" & Fm_enmProcType & "]", False)
                    Else
                        ' ﾘﾄﾗｲNG → ｷｬﾝｾﾙ
                        enmNextStep = E_RecoveryStepType.erst_NoticeCancel
                        Call zsubLog(strLog$, "Perform recovery step prescribed value selection (1: excess number of retries): TypeNo: [" & Fm_enmProcType & "]", False)
                    End If
                 
                 Case 2
                    '即続行
                    enmNextStep = E_RecoveryStepType.erst_NoticeForce
                    Call zsubLog(strLog$, "Perform recovery step prescribed value selection (2: No retry setting): TypeNo: [" & Fm_enmProcType & "]", False)
                 
                 Case 3
                    'ﾘﾄﾗｲ1回＋続行
                    ' Rep. 2015/12/08 by Y.Tanabe ***>
                    'If Fm_intRetryCount% <= 1 Then
                    If Fm_intRetryCount% = 0 Then
                    ' <***
                        ' ﾘﾄﾗｲ範囲内
                        enmNextStep = E_RecoveryStepType.erst_NoticeRetry
                        Call zsubLog(strLog$, "Perform recovery step specified value selection (3: next retry): TypeNo: [" & Fm_enmProcType & "]", False)
                    Else
                        ' ﾘﾄﾗｲNG → 続行
                        enmNextStep = E_RecoveryStepType.erst_NoticeForce
                        Call zsubLog(strLog$, "Perform recovery step prescribed value selection (3: Exceeded retry count): TypeNo: [" & Fm_enmProcType & "]", False)
                    End If
                    
                ' Ins. 2015/12/08 by Y.Tanabe ***>
                Case 4
                    'ﾘﾄﾗｲ1回
                    If Fm_intRetryCount% = 0 Then
                        ' ﾘﾄﾗｲ範囲内
                        enmNextStep = E_RecoveryStepType.erst_NoticeRetry
                        Call zsubLog(strLog$, "Perform recovery step prescribed value selection (4: next retry): TypeNo: [" & Fm_enmProcType & "]", False)
                    Else
                        ' ﾘﾄﾗｲNG
                        enmNextStep = E_RecoveryStepType.erst_WaitRelease
                        Call zsubLog(strLog$, "Perform recovery step prescribed value selection (4: Retry count exceeded): TypeNo: [" & Fm_enmProcType & "]", False)
                    
                        ' Ins. 2015/12/03 by Y.Tanabe ***>
                        If IsOnlineRemoteState() Then
                            ' HOST FrameID照合判定追加
                            If Me.ProcType = E_RecoveryProcType.erpt_FrameID Then
                                lngValue1& = g_clsEcidFolder.UnitByName(CStr(E_EcidList.EnableSubstReadingSM)).lngValue
                                lngValue2& = g_clsEcidFolder.UnitByName(CStr(E_EcidList.EnableFrameIDVerification)).lngValue
                                
                                ' Subst Reading Status状態遷移を使用する
                                If lngValue1& = 1& Then
                                    intBatchNum% = GetStageBatchNumber(E_StageKind.Alignment)
                                    intSlotNum% = GetStageLDSlotNumber(E_StageKind.Alignment)
                                    ' HOST照合あり
                                    If lngValue2& = 1& Then
                                        ' リカバリー処理を解除し、HOSTからProceedWithSubstrateとCancelSubstrate指示待ちとする
                                        Call Set_SubstReadingState_Wafer(E_SubstIDStatus.WaitingForHost, intBatchNum%, intSlotNum%)
                                    
                                        ' ﾘｶﾊﾞﾘｰを解除して、HOSTの指示を待つ
                                        enmNextStep = E_RecoveryStepType.erst_WaitRelease
                                    
                                    ' HOST照合なし(キャリア搬出後にチェックするらしい)
                                    Else
                                        Call Set_SubstReadingState_Wafer(E_SubstIDStatus.Confirmed, intBatchNum%, intSlotNum%)
                                        
                                        ' Forceを指示する
                                        enmNextStep = E_RecoveryStepType.erst_NoticeForce
                                    End If
                                                            
                                ' Subst Reading Status状態遷移を使用しない
                                Else
                                    ' Forceを指示する
                                    enmNextStep = E_RecoveryStepType.erst_NoticeForce
                                End If
                            End If
                        Else
                            ' Abortを指示する
                            enmNextStep = E_RecoveryStepType.erst_NoticeCancel
                        End If
                        ' <***
                    
                    End If
                
                ' <***
            End Select
            
        Case E_RecoveryStepType.erst_WaitRelease
            ' 解除待ち
            ' ﾘｶﾊﾞﾘ解除成立
            Call Reset(False) ' ﾘﾄﾗｲﾌﾗｸﾞ/ｵﾌでﾘｾｯﾄ
            ' log
            Call zsubLog(strLog$, "Recovery step processing end: TypeNo: [" & Fm_enmProcType & "]", False)
        
        
    End Select
    
    If Not (Fm_enmStep = E_RecoveryStepType.erst_WaitNg And _
           enmNextStep = E_RecoveryStepType.erst_WaitNg) Then
        ' 両方が同時にWaitNGではない
        If enmNextStep <> E_RecoveryStepType.erst_WaitNg Then
            ' 次ｽﾃｯﾌﾟが 0:erst_WaitNg 以外の時だけｾｯﾄする(ﾘｾｯﾄはﾘｾｯﾄ関数経由で行う)
            Fm_enmStep = enmNextStep
        End If
    End If
    
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], CurStep:[" & Fm_enmStep & "], NextStep:[" & enmNextStep & "]", True)
    End If
    On Error GoTo 0
    ProcessEvent& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunCheckRetryCount
' 機  能：ｴﾗｰ内部発報処理
' 引  数：なし
' 戻り値：結果 : True:ﾘﾄﾗｲ可, False:ﾘﾄﾗｲ不可(ﾘﾄﾗｲ上限ｵｰﾊﾞｰ)
' ---------------------------------------------------------------------------
Private Function zfunCheckRetryCount() As Boolean

    Dim blnRet  As Boolean
    
    blnRet = True
    
    If 0 < Fm_intMaxRetry% Then ' ﾘﾄﾗｲ最大回数の設定有
        If Fm_intMaxRetry% < Fm_intRetryCount% Then
            ' ﾘﾄﾗｲｵｰﾊﾞｰ
            blnRet = False
        End If
    End If
    
    zfunCheckRetryCount = blnRet

End Function

' ---------------------------------------------------------------------------
' 関数名：zsubDispDlg
' 機  能：ｷｬﾝｾﾙ処理を行う
' 引  数：なし
' ---------------------------------------------------------------------------
Private Sub zsubDispDlg()

    Dim strCaption  As String
    Dim strMessage  As String
    
    Call zsubGetDialogString(intNowBilingalFlag%, strCaption$, strMessage$)
    Call dlgRecovery.ShowMessageDialog(strCaption$, strMessage$, eDialogRet.eRetCancel, eButtonType.eBtnForceCancelRetry)

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubGetDialogString
' 機  能：ﾀﾞｲｱﾛｸﾞ表示用文字列取得関数
' 引  数：Integer : 表示言語ﾌﾗｸﾞ番号
' 　  　：String  : ﾀﾞｲｱﾛｸﾞｷｬﾌﾟｼｮﾝ用文字列
' 　  　：String  : ﾀﾞｲｱﾛｸﾞ表示用文字列
' ---------------------------------------------------------------------------
Private Sub zsubGetDialogString(ByVal intNowBilingalFlag As Integer, _
                                ByRef strCaption As String, _
                                ByRef strMsg As String)

    Select Case Fm_enmProcType
    
        Case E_RecoveryProcType.erpt_Wafer
            strCaption$ = "Wafer center position error recovery"
            strMsg$ = "Error occured during process." & vbCrLf & "Please check your work."
            
        Case E_RecoveryProcType.erpt_Peel
            strCaption$ = "Peel start position error recovery"
            strMsg$ = "Error occured during process." & vbCrLf & "Please check your work."
            
        Case E_RecoveryProcType.erpt_QrCode
            strCaption$ = "QR-Code read error recovery"
            strMsg$ = "Error occured during process." & vbCrLf & "Please check your work."
                
        Case E_RecoveryProcType.erpt_WaferID
            strCaption$ = "WaferID error recovery"
            strMsg$ = "Error occured during process." & vbCrLf & "Please check your work."
            
        Case E_RecoveryProcType.erpt_FrameID
            ' FrameID
            strCaption$ = "FrameID error recovery"
            strMsg$ = "Error occured during process." & vbCrLf & "Please check your work."
        
        Case Else
            ' ｴﾗ?
            Call zsubLog("zfunGetDialogString", "TypeNo:[" & Fm_enmProcType & "]", True)
            
    End Select
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubErrLog
' 機  能：ﾓｼﾞｭｰﾙ専用ｴﾗｰﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' 対象ﾃﾞｰﾀ無し
    
        strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("RecoveryManage." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLogEx
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String           : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：StringListClass  : ﾛｸﾞ文字列ﾘｽﾄ(詳細)
' 　  　：Boolean          : ｴﾗｰ用ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Private Sub zsubLogEx(ByVal strModName As String, _
                      ByRef pList As StringListClass, _
             Optional ByVal strDesc As String = "", _
             Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    If pList Is Nothing Then Exit Sub         ' 対象ﾘｽﾄ無し
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    strLog$ = "RecoveryManage." & strLog$
    Call pList.Insert&(0, strLog$)
    
    Call GS_LogEvtEx(pList, blnErr)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLog
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：String  : ﾛｸﾞ文字列(詳細)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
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
    
    Call GS_LogEvt("RecoveryManage." & strLog$, blnErr)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()
    
    Set m_clsOpal = New OpalClass
    
    Set m_clsWdt = New TimeScaleClass
    
    Set dlgRecovery = New frmMsgDialog
    Call Load(dlgRecovery)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call Unload(dlgRecovery)
    If Not dlgRecovery Is Nothing Then
        Set dlgRecovery = Nothing
    End If
    
    If Not m_clsWdt Is Nothing Then
        Set m_clsWdt = Nothing
    End If
    
    If Not m_clsOpal Is Nothing Then
        Set m_clsOpal = Nothing
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetExtRecoveryProc
' 引  数：Integer : ﾀﾞｲｱﾛｸﾞ応答番号
' 機  能：ﾘｶﾊﾞﾘﾀﾞｲｱﾛｸﾞからのｲﾍﾞﾝﾄ通知受け取り
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetExtRecoveryProc(ByVal enmAnsType As E_RecoveryAnsType) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    
    lngRet& = 2
    
    If Fm_enmStep <> E_RecoveryStepType.erst_WaitAckcRemote Then
        ' ﾀｲﾐﾝｸﾞ不正
        Call zsubLog("SetExtRecoveryProc", "HostRemoteRecovery selection refusal (timing incorrect) Ans: [" & CStr(enmAnsType) & "]", True)
        GoTo ExitFunc
    End If
            
    Select Case enmAnsType
        Case E_RecoveryAnsType.erat_Force
            ' 強制続行選択動作へ
            Fm_enmStep = E_RecoveryStepType.erst_NoticeForce
            Call zsubLog("SetExtRecoveryProc", "Implementation of selection of HostRemoteRecovery Ans: [" & CStr(enmAnsType) & "]")
            lngRet& = 0
        
        Case E_RecoveryAnsType.erat_Cancel
            ' ｷｬﾝｾﾙ選択動作へ
            Fm_enmStep = E_RecoveryStepType.erst_NoticeCancel
            Call zsubLog("SetExtRecoveryProc", "Implementation of selection of HostRemoteRecovery Ans: [[" & CStr(enmAnsType) & "]")
            lngRet& = 0
        
        Case E_RecoveryAnsType.erat_Retry
            ' ﾘﾄﾗｲ選択動作へ
            
            ' ﾘﾄﾗｲｶｳﾝﾄのﾁｪｯｸ
            If Not zfunCheckRetryCount Then
                ' ﾘﾄﾗｲ回数不正
                Call zsubLog("SetExtRecoveryProc", "HostRemoteRecovery selection rejection (number of retries exceeded) Ans: [" & CStr(enmAnsType) & "]", True)
                
                Fm_enmStep = E_RecoveryStepType.erst_NoticeCancel
                Call zsubLog("SetExtRecoveryProc", "Proxy selection of HostRemoteRecovery due to exceeding number of times Ans: [" & CStr(E_RecoveryAnsType.erat_Cancel) & "]")
                GoTo ExitFunc
            End If
            
            Fm_enmStep = E_RecoveryStepType.erst_NoticeRetry
            Call zsubLog("SetExtRecoveryProc", "Implementation of selection of HostRemoteRecovery Ans: [" & CStr(enmAnsType) & "]")
            lngRet& = 0
        
        Case Else
            ' 未知の選択
            Call zsubLog("SetExtRecoveryProc", "Implementation of selection of HostRemoteRecovery Ans: [" & CStr(enmAnsType) & "]", True)
            lngRet& = 3
            
    End Select
        
ExitFunc:
    SetExtRecoveryProc = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：dlgRecovery_ResponseSet
' 引  数：Integer : ﾀﾞｲｱﾛｸﾞ応答番号
' 機  能：ﾘｶﾊﾞﾘﾀﾞｲｱﾛｸﾞからのｲﾍﾞﾝﾄ通知受け取り
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub dlgRecovery_ResponseSet(ByVal intResNo As Integer)

    Dim strLog          As String
    Dim intCasNum       As Integer
    Dim intSlotNum      As Integer
    Dim intSetFlag      As Integer
    Dim intWaferMax     As Integer
    Dim lngAns          As Long
    Dim eStageKind      As E_StageKind
    
    strLog$ = "dlgRecover_ResponseSet"
    
    ' エラーリカバリ表示
    Select Case intResNo%
        Case eDialogRet.eRetOK
            ' エラーリカバリ表示応答設定 (続行)
            Me.AnsType = E_RecoveryAnsType.erat_Force
            
            If Fm_enmProcType = E_RecoveryProcType.erpt_Peel Then
                eStageKind = E_StageKind.TurnTablePeel
                intSetFlag% = DEFP_WPS_21_SKIP_PEEL%
            
            ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_Wafer Then
                eStageKind = E_StageKind.Alignment
                intSetFlag% = DEFP_WPS_05_SKIP_LDALGN%
            
            ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_QrCode Then
                eStageKind = E_StageKind.TransferRobot
                intSetFlag% = DEFP_WPS_09_SKIP_QRREAD%
            
            ' Rep. 2015/11/04 by Y.Tanabe ***>
            'ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_Notch Then
            '    eStageKind = E_StageKind.Alignment
            '    intSetFlag% = DEFP_WPS_05_SKIP_LDALGN%
                
            ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_WaferID Then
                eStageKind = E_StageKind.Alignment
           
            ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_FrameID Then
                eStageKind = E_StageKind.Alignment
           ' <***
           End If
            
        Case eDialogRet.eRetCancel
            ' エラーリカバリ表示応答設定 (ｶｾｯﾄ収納)
            Me.AnsType = E_RecoveryAnsType.erat_Cancel
            
            If Fm_enmProcType = E_RecoveryProcType.erpt_Peel Then
                eStageKind = E_StageKind.TurnTablePeel
                intSetFlag% = DEFP_WPS_22_NG_PEEL%
            
            ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_Wafer Then
                eStageKind = E_StageKind.Alignment
                intSetFlag% = DEFP_WPS_06_NG_LDALGN%
            
            ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_QrCode Then
                eStageKind = E_StageKind.TransferRobot
                intSetFlag% = DEFP_WPS_10_NG_QRREAD%
            
            ' Rep. 2015/11/04 by Y.Tanabe ***>
            'ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_Notch Then
            '    eStageKind = E_StageKind.Alignment
            '    intSetFlag% = DEFP_WPS_06_NG_LDALGN%
                        
            ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_WaferID Then
                eStageKind = E_StageKind.Alignment
                
            ElseIf Fm_enmProcType = E_RecoveryProcType.erpt_FrameID Then
                eStageKind = E_StageKind.Alignment
            ' <***
            End If
                        
        Case eDialogRet.eRetRetry
            ' エラーリカバリ表示応答設定 (リトライ)
            Me.AnsType = E_RecoveryAnsType.erat_Retry
            
    End Select
    
    If 0 < intSetFlag% Then

        intSlotNum% = GetStageLDSlotNumber(eStageKind)
        intWaferMax% = g_typSystemParam.typWaferMax.intMaxWafer(0)
        If 1 <= intSlotNum% = 0 And intSlotNum% <= intWaferMax% Then
            lngAns& = SetCurPosStatus&(eStageKind, intSetFlag%, intSlotNum%)
        End If
    End If
    
    If Not dlgRecovery Is Nothing Then
        ' メッセージダイアログを閉じる
        Call dlgRecovery.HideMessageDialog
    End If

End Sub
' <===
